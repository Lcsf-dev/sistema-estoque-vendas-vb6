Attribute VB_Name = "modSeguranca"
Option Explicit

Private Declare Function BCryptOpenAlgorithmProvider Lib "bcrypt.dll" (ByRef identificador As Long, ByVal algoritmo As Long, ByVal implementacao As Long, ByVal opcoes As Long) As Long
Private Declare Function BCryptCloseAlgorithmProvider Lib "bcrypt.dll" (ByVal identificador As Long, ByVal opcoes As Long) As Long
Private Declare Function BCryptGenRandom Lib "bcrypt.dll" (ByVal identificador As Long, ByRef memoria As Any, ByVal tamanho As Long, ByVal opcoes As Long) As Long
Private Declare Function BCryptDeriveKeyPBKDF2 Lib "bcrypt.dll" (ByVal identificador As Long, ByRef senha As Any, ByVal tamanhoSenha As Long, ByRef valorAleatorio As Any, ByVal tamanhoAleatorio As Long, ByVal iteracoesBaixo As Long, ByVal iteracoesAlto As Long, ByRef resultado As Any, ByVal tamanhoResultado As Long, ByVal opcoes As Long) As Long
Private Declare Function CoCreateGuid Lib "ole32.dll" (ByRef identificadorUnico As Any) As Long
Private Declare Function StringFromGUID2 Lib "ole32.dll" (ByRef identificadorUnico As Any, ByVal destino As Long, ByVal tamanho As Long) As Long

Public IdentificadorSessao As String
Public UsuarioAtual As Long
Public PerfilAtual As String
Public NomeUsuarioAtual As String

' Inicia na tela de acesso. O painel só é aberto após autenticação no banco.
Public Sub Main()
    frmAcesso.Show
End Sub

' Identifica uma tentativa de venda independentemente do número comercial gerado no servidor.
Public Function NovoGUID() As String
    Dim dados(0 To 15) As Byte, memoria As String

    If CoCreateGuid(dados(0)) <> 0 Then
        Err.Raise vbObjectError + 230, , "Falha ao criar identificador."
    End If
    memoria = String$(39, vbNullChar)
    If StringFromGUID2(dados(0), StrPtr(memoria), 39) = 0 Then
        Err.Raise vbObjectError + 231, , "Falha ao formatar identificador."
    End If
    NovoGUID = Mid$(memoria, 2, 36)
End Function

' Gera 16 bytes por credencial para diferenciar derivações mesmo quando duas senhas coincidem.
Public Function GerarValorAleatorio() As String
    Dim bytesAleatorios(0 To 15) As Byte, indiceItem As Long

    If BCryptGenRandom(0, bytesAleatorios(0), 16, 2) <> 0 Then
        Err.Raise vbObjectError + 232, , "Falha no gerador criptográfico."
    End If
    For indiceItem = 0 To 15
        GerarValorAleatorio = GerarValorAleatorio & Right$("0" & Hex$(bytesAleatorios(indiceItem)), 2)
    Next indiceItem
End Function

' Reconstrói o valor aleatório a partir do hexadecimal e produz a prova usada no acesso.
' Alterar os parâmetros de derivação exige compatibilidade com as credenciais já gravadas.
Public Function DerivarSenha(ByVal senha As String, ByVal aleatorioHexadecimal As String) As String
    Dim valorAleatorio(0 To 15) As Byte, chaveDerivada(0 To 31) As Byte, bytesSenha() As Byte
    Dim provedor As Long, retorno As Long, indiceItem As Long, algoritmo As String
    Dim numero As Long, descricao As String

    On Error GoTo Falha

    If Len(senha) = 0 Or Len(senha) > 128 Or Len(aleatorioHexadecimal) <> 32 Then
        Err.Raise vbObjectError + 233, , "Senha ou valor aleatório inválido."
    End If
    For indiceItem = 0 To 15
        valorAleatorio(indiceItem) = CByte("&H" & Mid$(aleatorioHexadecimal, indiceItem * 2 + 1, 2))
    Next indiceItem
    ' Formato fixo: PBKDF2-HMAC-SHA256, 600000 iterações, senha UTF-16LE.
    bytesSenha = senha
    algoritmo = "SHA256"
    retorno = BCryptOpenAlgorithmProvider(provedor, StrPtr(algoritmo), 0, 8)
    If retorno <> 0 Then
        Err.Raise vbObjectError + 234, , "Não foi possível abrir o provedor criptográfico."
    End If
    retorno = BCryptDeriveKeyPBKDF2(provedor, bytesSenha(0), UBound(bytesSenha) + 1, valorAleatorio(0), 16, 600000, 0, chaveDerivada(0), 32, 0)
    If retorno <> 0 Then
        Err.Raise vbObjectError + 235, , "Falha ao derivar a senha."
    End If
    For indiceItem = 0 To 31
        DerivarSenha = DerivarSenha & Right$("0" & Hex$(chaveDerivada(indiceItem)), 2)
    Next indiceItem
    BCryptCloseAlgorithmProvider provedor, 0
    Erase bytesSenha
    Exit Function

Falha:
    numero = Err.Number
    descricao = Err.Description
    ' Libera o provedor quando a abertura teve sucesso e descarta o vetor temporário
    ' da senha antes de devolver o erro ao chamador.
    If provedor <> 0 Then
        BCryptCloseAlgorithmProvider provedor, 0
    End If
    Erase bytesSenha
    Err.Raise numero, "DerivarSenha", descricao
End Function

' O banco espera dois campos hexadecimais separados por dois-pontos. O primeiro
' permite repetir a derivação no próximo acesso sem armazenar a senha original.
Public Function CriarCredencial(ByVal senha As String) As String
    Dim valorAleatorio As String

    If Len(senha) < 8 Or Len(senha) > 128 Then
        Err.Raise vbObjectError + 236, , "Use uma senha com 8 a 128 caracteres."
    End If
    valorAleatorio = GerarValorAleatorio()
    CriarCredencial = valorAleatorio & ":" & DerivarSenha(senha, valorAleatorio)
End Function
