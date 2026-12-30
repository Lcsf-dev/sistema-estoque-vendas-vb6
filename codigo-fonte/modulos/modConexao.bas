Attribute VB_Name = "modConexao"
Option Explicit

Private Declare Function LerIni Lib "kernel32" Alias "GetPrivateProfileStringA" (ByVal secao As String, ByVal chave As String, ByVal padrao As String, ByVal destino As String, ByVal limite As Long, ByVal arquivo As String) As Long
Private mServidor As String
Private mBanco As String

' Usa os padrões apenas na ausência de sev.ini. Um arquivo incompleto deve falhar
' em vez de combinar parâmetros locais com um destino padrão inesperado.
Private Function Opcao(ByVal chave As String, ByVal padrao As String) As String
    Dim valor As String, caracteresLidos As Long, arquivo As String

    arquivo = App.Path & "\sev.ini"
    valor = String$(130, vbNullChar)
    If Len(Dir$(arquivo)) > 0 Then
        padrao = ""
    End If
    caracteresLidos = LerIni("Banco", chave, padrao, valor, Len(valor), arquivo)
    valor = Left$(valor, caracteresLidos)
    If caracteresLidos = 0 Or caracteresLidos > 64 Or valor Like "*[!A-Za-z0-9_.-]*" Then
        Err.Raise vbObjectError + 310, , "Confira o arquivo sev.ini."
    End If
    If chave = "Instancia" And valor Like "*[!A-Za-z0-9_]*" Then
        Err.Raise vbObjectError + 310, , "Confira a instância em sev.ini."
    End If
    If chave = "Nome" And valor Like "*[!A-Za-z0-9_]*" Then
        If Not (UCase$(valor) Like "SEV_DB_#.#") Then
            Err.Raise vbObjectError + 310, , "Confira o banco em sev.ini."
        End If
    End If
    Opcao = valor
End Function

' Mantém o mesmo destino durante a execução para que a venda e sua recuperação
' usem a configuração lida no primeiro acesso.
Private Sub CarregarConfiguracaoBanco()
    If Len(mServidor) = 0 Then
        mBanco = Opcao("Nome", "SEV_DB_1.3")
        mServidor = Opcao("Servidor", ".") & "\" & Opcao("Instancia", "SQLEXPRESS")
    End If
End Sub

' O PDV grava esta identificação normalizada junto à chave para não consultar
' uma pendência em outro servidor ou banco.
Public Function ContextoBanco() As String
    CarregarConfiguracaoBanco
    ContextoBanco = LCase$(mServidor & "|" & mBanco)
End Function

' Usa a conta Windows do processo e exige criptografia. Só o servidor indicado
' por ponto dispensa a validação da cadeia do certificado na conexão do cliente.
Public Function AbrirConexao() As ADODB.Connection
    Dim conexao As ADODB.Connection, inicio As Double, numero As Long

    On Error GoTo Falha

    inicio = Timer
    CarregarConfiguracaoBanco
    Set conexao = New ADODB.Connection
    conexao.ConnectionTimeout = 15
    conexao.CommandTimeout = 30
    conexao.ConnectionString = "Provider=MSOLEDBSQL19;Data Source=" & mServidor & _
        ";Initial Catalog=" & mBanco & ";Integrated Security=SSPI;Use Encryption for Data=Mandatory;" & _
        "Trust Server Certificate=" & IIf(Left$(mServidor, 2) = ".\", "True", "False") & ";"
    conexao.Open
    Set AbrirConexao = conexao
    Exit Function

Falha:
    numero = Err.Number
    RegistrarFalha "modConexao.AbrirConexao", "-", numero, inicio, "conectar", conexao
    Err.Raise numero, "AbrirConexao", "Não foi possível conectar. Confira sev.ini, o serviço SQL e o certificado."
End Function

' Separa os arquivos de suporte e de recuperação por perfil do Windows.
Public Function PastaLocal() As String
    Dim pasta As String

    pasta = Environ$("LOCALAPPDATA")
    If Len(pasta) = 0 Then
        Err.Raise vbObjectError + 311, , "Perfil local indisponível."
    End If
    pasta = pasta & "\SEV"
    If Len(Dir$(pasta, vbDirectory)) = 0 Then
        MkDir pasta
    End If
    PastaLocal = pasta & "\"
End Function

' O Timer volta a zero à meia-noite. Compensa a virada do dia em operações curtas.
Public Function DuracaoMs(ByVal inicio As Double) As Long
    Dim segundos As Double

    segundos = Timer - inicio
    If segundos < 0 Then
        segundos = segundos + 86400#
    End If
    DuracaoMs = CLng(segundos * 1000)
End Function

' Limita o arquivo de suporte a uma geração anterior e à atual. Uma falha de escrita
' não deve substituir o erro original da operação.
Public Sub RegistrarFalha(ByVal rotina As String, ByVal procedimento As String, ByVal numero As Long, ByVal inicio As Double, ByVal etapa As String, ByVal conexaoBanco As ADODB.Connection, Optional ByVal operacao As String = "")
    Dim arquivo As String, canal As Integer, detalhe As ADODB.Error, codigos As String
    ' Lista permitida de metadados. Nunca persistir mensagens do provedor ou argumentos.
    On Error GoTo Saida

    If Not conexaoBanco Is Nothing Then
        For Each detalhe In conexaoBanco.Errors
            codigos = codigos & " SQL=" & detalhe.NativeError & " ADO=" & detalhe.Number
        Next detalhe
    End If
    arquivo = PastaLocal() & "suporte.log"
    If Len(Dir$(arquivo)) > 0 Then
        If FileLen(arquivo) >= 1048576 Then
            If Len(Dir$(arquivo & ".1")) > 0 Then
                Kill arquivo & ".1"
            End If
            Name arquivo As arquivo & ".1"
        End If
    End If
    canal = FreeFile
    Open arquivo For Append As #canal
    Print #canal, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " " & rotina & " " & procedimento & " etapa=" & etapa & " erro=" & numero & codigos & " ms=" & DuracaoMs(inicio) & " operacao=" & operacao

Saida:
    On Error Resume Next
    If canal > 0 Then
        Close #canal
    End If
End Sub
