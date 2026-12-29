# Instalação, atualização e retorno do SEV 1.3

## Preparação

Execute os comandos na raiz do repositório, em PowerShell 7. Use o runtime VB6, ADO 2.8 e MSOLEDBSQL19 de 32 bits e uma instância SQL Server Express compatível com os scripts. O VB6 é necessário para compilar. O instalador local não redistribui componentes. Não altere proteções do Windows.

Para banco novo, use `banco-de-dados\Instalar-Banco.ps1`. Para banco existente, confirme que a base 1.2 inclui até 006, sem mudanças locais incompatíveis nas procedures. A atualização verifica objetos essenciais e registra 001, 003, 002, 004, 005 e 006 como linha de base. A data registrada é a conferência. Ela não comprova a data histórica de aplicação.

## Atualização de uma base 1.2

1. Ensaie em cópia isolada, restaurada por um administrador. Preserve a instalação anterior e o arquivo de configuração. Confira os saldos, vendas, cadastros e caixas antes e depois. O runner testa a migração SQL em base descartável. O ensaio completo usa `-EnsaiarAtualizacao` e restaura o backup em outra base temporária.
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
6. Antes de liberar gravações, confira schema 007 no diagnóstico, contagens e saldos. Execute `banco-de-dados/diagnostico/002_Conciliar.sql` no banco correto com leitor autorizado, sem escrita concorrente.

## Retorno

Em falha antes do commit, confira se a transação foi revertida e mantenha a versão anterior. Após commit, preserve o schema 007 e as vendas. Resolva pendências na 1.3 antes de testar o EXE anterior em cópia da base atualizada. A 1.2 não lê o arquivo de recuperação. Só retome com ela após validar os fluxos e a compatibilidade. Não reverta o banco por cima de vendas novas. Se precisar de restauração, preserve também o estado atual, restaure em outro banco e concilie os lançamentos posteriores com autorização e auditoria. Veja [backup e restauração](BACKUP_RESTAURACAO.md).
