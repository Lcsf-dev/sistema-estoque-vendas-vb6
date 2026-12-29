# Testes do banco

Execute `./banco-de-dados/testes/Executar-Testes.ps1` a partir do repositório. Pode informar `-Servidor '.\SQLEXPRESS'`. São usados apenas dados fictícios num banco novo cujo nome começa com `SEV_TESTES_` e termina com um GUID.

O runner instala até a 006 e testa a atualização para a 007 com dados fictícios. Uma falha lança uma exceção e encerra com erro. A limpeza no bloco `finally` remove exclusivamente o banco criado pelo runner. Use `-ConservarBanco` para inspecionar o resultado no SSMS.

Os valores fixos de credencial usados no teste são fixtures artificiais para exercitar as procedures, não senhas reais nem um cadastro padrão da aplicação. O teste de PBKDF2 no VB6 foi uma verificação separada, descrita em `documentacao/VALIDACAO.md`.

`002_TestarValidacoesServico.sql` deve ser chamado pelo runner, depois da criação da conta fictícia. O script recusa bancos fora do prefixo de testes e desfaz cada tentativa com rollback. A sessão é criada dentro da transação de cada caso.

Cobertura: serviço inválido, sessão, cadastro, rowversion, venda mista, troco, duplicação de requisição, venda sem estoque/caixa, desconto acima do limite, pagamento divergente, cancelamento, suprimento/sangria, fechamento e autorização por perfil.

Esses testes não fazem benchmark, não simulam queda de energia e não substituem validação operacional. O teste simultâneo de duas vendas da última unidade foi executado durante a implementação, conforme o registro de validação; o runner deste diretório ainda não automatiza esse cenário paralelo.

## Cobertura da versão 1.3

O runner reserva a opção `-BaseTeste12` para bancos `SEV_TESTES_<GUID>`, popula a base anterior e aplica o SQL 007 dentro de uma transação. Valida preservação do estoque, permissões, reconciliação, bloqueio concorrente, identidade do operador e divergência de conteúdo. O modo padrão não chama o atualizador com backup. O ensaio gráfico do executável é separado. Consulte [validação](../../documentacao/VALIDACAO.md).

```powershell
.\banco-de-dados\testes\Executar-Testes.ps1 -Servidor '.\SQLEXPRESS' -EnsaiarAtualizacao -MedirConsultas
```

`-EnsaiarAtualizacao` usa a pasta de backup da instância, testa a reexecução e restaura a cópia em `SEV_RESTAURACAO_<GUID>`. Essa cópia é removida após o teste. O arquivo de backup de teste fica no servidor para limpeza controlada. `-MedirConsultas` habilita Query Store exclusivamente na base descartável e resume as instruções de painel e paginação. A coleta opcional usa STRING_AGG e requer SQL Server 2017 ou mais recente.
