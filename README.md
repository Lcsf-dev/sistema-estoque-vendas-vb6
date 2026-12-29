<img src="imagens/identidade-visual/cubo.svg" alt="Cubo do SEV" width="82">

# SEV · Sistema de Estoque e Vendas

**Controle hoje. Cresça amanhã.**

O SEV 1.3 acompanha a operação de uma loja que vende produtos e serviços no mesmo atendimento. O operador confere o caixa, monta a venda e divide o pagamento. O banco registra a venda, os recebimentos e a saída dos produtos em uma única transação.

![Painel da versão 1.3 com os indicadores de vendas e os atalhos da operação](imagens/capturas-de-tela/SEV-1.3.png)

## 📌 Funcionalidades

| Área | O que o operador pode fazer |
|---|---|
| Cadastros | Pesquisar, editar e inativar produtos, serviços, categorias, fornecedores e clientes |
| Estoque | Registrar entradas e saídas com motivo e consultar produtos abaixo do mínimo |
| Caixa | Abrir um terminal, lançar suprimentos e sangrias e conferir diferenças no fechamento |
| PDV | Combinar produtos e serviços, aplicar descontos por perfil e receber em dinheiro, PIX e cartões |
| Histórico | Consultar itens e pagamentos, cancelar com estorno, exportar a página em CSV e conferir a auditoria |
| Administração | Gerenciar perfis e usuários, ajustar limites, verificar a conexão e criar cópias de segurança |

Se a conexão cair durante a finalização, o PDV consulta a chave gravada antes do envio. Assim, o operador consegue descobrir se a venda foi registrada antes de tentar cobrar de novo.

## 🖥️ Tecnologias

O cliente Windows usa Visual Basic 6, controles nativos, ADO 2.8 e Microsoft OLE DB Driver 19 de 32 bits. No SQL Server Express, 19 tabelas, 48 procedimentos, 5 gatilhos e uma visão sustentam a operação. O PowerShell automatiza a instalação, a atualização e os testes.

O SEV registra pagamentos informados pelo operador. Emissão fiscal, processamento bancário, TEF, impressão e ordens de serviço ficam fora do escopo.

## 📁 Estrutura

```text
codigo-fonte/           SistemaEstoqueVendas.vbp, formularios/ e modulos/
banco-de-dados/         estrutura/, migracoes/, consultas/, diagnostico/ e testes/
imagens/                identidade-visual/ e capturas-de-tela/
documentacao/           Arquitetura, operação e manutenção
compilacao/             Executável e sev.ini locais, ignorados pelo Git
Instalar-SEV.ps1        Instalação por usuário
sev.exemplo.ini         Modelo sem credenciais
```

## ⚙️ Instalação rápida

1. Confira os [pré-requisitos e as permissões](documentacao/MANUTENCAO_E_TESTES.md). Para uma instalação nova, execute `.\banco-de-dados\Instalar-Banco.ps1` na raiz pelo PowerShell 7. O destino padrão é `.\SQLEXPRESS`, banco `SEV_DB_1.3`. Para uma base 1.2, siga o [procedimento de atualização](documentacao/MANUTENCAO_E_TESTES.md#atualizacao).
2. Abra [SistemaEstoqueVendas.vbp](codigo-fonte/SistemaEstoqueVendas.vbp) no VB6 e gere `compilacao\SistemaEstoqueVendas.exe`. Crie a pasta de saída caso esteja ausente.
3. Confira a configuração, execute `.\Instalar-SEV.ps1` e abra o atalho **SEV 1.3**. Crie o administrador no primeiro acesso. Não há senha padrão.

## Histórico

| Versão | Principais mudanças |
|---|---|
| 1.3 | Identidade do cubo, painel de sete dias, diagnóstico, recuperação de vendas, permissões SQL, registros locais e migração 007 |
| 1.2 | Menu lateral, telas adaptáveis, atalhos e destaque para totais e troco no PDV |
| Base inicial versionada | Cadastros, caixa, estoque, usuários, vendas, consultas, backup e testes isolados com 45 procedimentos, 5 gatilhos e uma visão |

## Documentação

- [Arquitetura e banco](documentacao/ARQUITETURA_E_BANCO.md) explica as decisões técnicas, o DER e as regras transacionais.
- [Guia do usuário](documentacao/GUIA_DO_USUARIO.md) acompanha o trabalho do primeiro acesso ao fechamento.
- [Manutenção e testes](documentacao/MANUTENCAO_E_TESTES.md) reúne instalação, recuperação, diagnóstico e evidências de validação.
