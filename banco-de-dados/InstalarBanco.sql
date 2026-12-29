:ON ERROR EXIT
-- Executar em modo SQLCMD, a partir da raiz do repositório.
-- Instalação NOVA: aborta se SEV_DB já contiver tabelas de usuário.
-- Não cria usuários nem senhas padrão.
:r "banco-de-dados\migracoes\001_EstruturaInicial.sql"
:r "banco-de-dados\migracoes\003_Operacoes.sql"
:r "banco-de-dados\migracoes\002_Cadastros.sql"
:r "banco-de-dados\migracoes\004_IntegrarServicoExistente.sql"
:r "banco-de-dados\migracoes\005_AuditoriaCadastros.sql"
:r "banco-de-dados\migracoes\006_PainelRelatorios.sql"
:r "banco-de-dados\migracoes\007_Confiabilidade.sql"
