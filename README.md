<img src="imagens/identidade-visual/cubo.svg" alt="Cubo do SEV" width="82">

# 📦 SEV 1.3 · Sistema de Estoque e Vendas

**Controle hoje. Cresça amanhã.**

O SEV reúne produtos e serviços na mesma venda. O operador pode dividir o pagamento entre dinheiro, Pix e cartões, consultar o estoque e conferir o caixa ao fim do turno.

**Ambiente de validação** — O projeto foi validado com dados fictícios em ambiente de testes. Não houve operação comercial em produção.

![Painel da versão 1.3 com os indicadores de vendas e os atalhos da operação](imagens/capturas-de-tela/SEV-1.3.png)

## 📌 Funcionalidades

| Área | O que o operador pode fazer conforme o perfil |
|---|---|
| Cadastros | Pesquisar, editar e inativar produtos, serviços, categorias, fornecedores e clientes |
| Estoque | Registrar entradas e saídas com motivo e consultar produtos no limite mínimo ou abaixo dele |
| Caixa | Abrir um terminal, lançar suprimentos e sangrias e conferir diferenças no fechamento |
| PDV | Combinar produtos e serviços, aplicar descontos por perfil e receber em dinheiro, PIX e cartões |
| Histórico | Consultar itens e pagamentos, cancelar com estorno, exportar a página em CSV e conferir a auditoria |
| Administração | Cadastrar usuários, atribuir perfis, ajustar limites, verificar a conexão e criar cópias de segurança |

## 🔎 Diferenciais técnicos

| Mecanismo | Aplicação no SEV |
|---|---|
| Transações | A venda, os pagamentos, a baixa dos produtos e os movimentos de caixa são confirmados juntos. |
| Concorrência | Bloqueios protegem o saldo durante a venda. `rowversion` detecta edições simultâneas nos cadastros comerciais. |
| Idempotência | O PDV grava uma chave antes do envio. Após perda de conexão, o operador pode consultar o resultado sem repetir a cobrança. |
| Auditoria | Gatilhos registram os valores anteriores e novos dos cadastros. O cancelamento preserva a venda e o motivo. |
| Segurança | A conexão usa autenticação Windows. O banco valida sessão e permissões do usuário do SEV. |
| Testes automatizados | A [suíte de integração](documentacao/MANUTENCAO_E_TESTES.md#testes) verifica vendas, estornos, permissões e atualização em bases descartáveis. |

## 🖥️ Tecnologias

O cliente Windows usa Visual Basic 6 (VB6), controles nativos, ADO 2.8 e Microsoft OLE DB Driver 19 de 32 bits. No SQL Server Express, 19 tabelas, 48 procedimentos, 5 gatilhos e uma visão sustentam a operação. O PowerShell automatiza a instalação, a atualização e os testes.

O SEV registra pagamentos informados pelo operador. Emissão fiscal, processamento bancário, TEF, impressão e ordens de serviço ficam fora do escopo.

## 📁 Estrutura do projeto

```text
codigo-fonte/           SistemaEstoqueVendas.vbp, formularios/ e modulos/
banco-de-dados/         migracoes/, consultas/, diagnostico/ e testes/
imagens/                identidade-visual/ e capturas-de-tela/
documentacao/           Arquitetura, operação e manutenção
compilacao/             Executável e sev.ini locais, ignorados pelo Git
Instalar-SEV.ps1        Instalação por usuário
sev.exemplo.ini         Modelo sem credenciais
```

## ⚙️ Instalação rápida

1. Confira os [pré-requisitos e as permissões](documentacao/MANUTENCAO_E_TESTES.md#preparacao). Para uma instalação nova, execute `.\banco-de-dados\Instalar-Banco.ps1` na raiz pelo PowerShell 7. O destino padrão é `.\SQLEXPRESS`, banco `SEV_DB_1.3`. Para uma base 1.2, siga o [procedimento de atualização](documentacao/MANUTENCAO_E_TESTES.md#atualizacao).
2. Abra [SistemaEstoqueVendas.vbp](codigo-fonte/SistemaEstoqueVendas.vbp) no VB6 e gere `compilacao\SistemaEstoqueVendas.exe`. Crie a pasta de saída caso esteja ausente.
3. Confira a configuração, execute `.\Instalar-SEV.ps1` e abra o atalho **SEV 1.3**. Crie o administrador no primeiro acesso. Não há senha padrão.

## 🗓️ Histórico

| Versão | Principais mudanças |
|---|---|
| 1.3 | Identidade do cubo, painel de sete dias, diagnóstico, recuperação de vendas, permissões SQL, registros locais e migração 007 |
| 1.2 | Menu lateral, telas adaptáveis, atalhos e destaque para totais e troco no PDV |
| Base inicial versionada | Cadastros, caixa, estoque, usuários, vendas, consultas, backup e testes isolados com 45 procedimentos, 5 gatilhos e uma visão |

## 📚 Documentação

- [Arquitetura e banco](documentacao/ARQUITETURA_E_BANCO.md) explica as decisões técnicas, o DER e as regras transacionais.
- [Guia do usuário](documentacao/GUIA_DO_USUARIO.md) acompanha o trabalho do primeiro acesso ao fechamento.
- [Manutenção e testes](documentacao/MANUTENCAO_E_TESTES.md) reúne instalação, recuperação, diagnóstico e evidências de validação.
