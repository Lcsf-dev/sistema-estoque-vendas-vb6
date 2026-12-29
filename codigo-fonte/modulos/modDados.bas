Attribute VB_Name = "modDados"
Option Explicit

Public Function Consultar(ByVal procedimento As String, ParamArray argumentos() As Variant) As ADODB.Recordset
    Dim conexaoBanco As ADODB.Connection
    Dim comando As ADODB.Command
    Dim registros As ADODB.Recordset
    Dim indiceItem As Long, etapa As String, operacao As String
    Dim numero As Long, descricao As String
    Dim inicio As Double

    On Error GoTo Falha

    inicio = Timer
    etapa = "conectar"
    For indiceItem = LBound(argumentos) To UBound(argumentos) Step 2
        If LCase$(CStr(argumentos(indiceItem))) = "@chave" Then
            operacao = CStr(argumentos(indiceItem + 1))
        End If
    Next indiceItem
    Set conexaoBanco = AbrirConexao()
    Set comando = New ADODB.Command
    Set comando.ActiveConnection = conexaoBanco
    comando.CommandText = procedimento
    comando.CommandType = adCmdStoredProc
    comando.CommandTimeout = 30
    If LCase$(procedimento) = "dbo.usp_backupcriar" Then
        comando.CommandTimeout = 600
    End If
    etapa = "parametros"
    comando.Parameters.Refresh
    Dim parametro As ADODB.Parameter

    ' O servidor valida a sessão e as permissões mesmo quando o botão está habilitado.
    For Each parametro In comando.Parameters
        If LCase$(parametro.Name) = "@token" Then
            parametro.Value = "{" & IdentificadorSessao & "}"
        End If
    Next parametro
    For indiceItem = LBound(argumentos) To UBound(argumentos) Step 2
        ' O driver informa tamanho zero para NVARCHAR(MAX); defina o tamanho real.
        Set parametro = comando.Parameters(CStr(argumentos(indiceItem)))
        If parametro.Type = adVarWChar Or parametro.Type = adVarChar Or parametro.Type = adLongVarWChar Or parametro.Type = adLongVarChar Then
            If parametro.Size = 0 And Not IsNull(argumentos(indiceItem + 1)) Then
                parametro.Size = Len(CStr(argumentos(indiceItem + 1)))
                If parametro.Size = 0 Then
                    parametro.Size = 1
                End If
            End If
        End If
        If comando.Parameters(CStr(argumentos(indiceItem))).Type = adGUID And Not IsNull(argumentos(indiceItem + 1)) Then
            comando.Parameters(CStr(argumentos(indiceItem))).Value = "{" & Replace(Replace(CStr(argumentos(indiceItem + 1)), "{", ""), "}", "") & "}"
        Else
            comando.Parameters(CStr(argumentos(indiceItem))).Value = argumentos(indiceItem + 1)
        End If
    Next indiceItem
    Set registros = New ADODB.Recordset
    registros.CursorLocation = adUseClient
    etapa = "executar"
    registros.Open comando, , adOpenStatic, adLockReadOnly
    etapa = "desconectar"
    ' Desvincule os dados antes de devolver a conexão ao provedor.
    Set registros.ActiveConnection = Nothing
    conexaoBanco.Close
    Set Consultar = registros
    Exit Function

Falha:
    numero = Err.Number
    descricao = Err.Description
    descricao = MensagemDados(conexaoBanco, descricao)
    RegistrarFalha "modDados.Consultar", procedimento, numero, inicio, etapa, conexaoBanco, operacao
    On Error Resume Next
    If Not registros Is Nothing Then
        If registros.State <> 0 Then
            registros.Close
        End If
    End If
    If Not conexaoBanco Is Nothing Then
        If conexaoBanco.State <> 0 Then
            conexaoBanco.Close
        End If
    End If
    On Error GoTo 0

    Err.Raise numero, procedimento, descricao
End Function

Public Function Texto(ByVal valor As Variant) As String
    If IsNull(valor) Then
        Texto = ""
    Else
        Texto = CStr(valor)
    End If
End Function

Public Function Dinheiro(ByVal entrada As String) As Currency
    Dim indiceItem As Long, casas As Long, inteiros As Long
    Dim separador As Boolean, caractere As String, valor As Variant

    entrada = Trim$(entrada)
    valor = CDec(0)
    If Len(entrada) = 0 Or Len(entrada) > 20 Then
        GoTo Invalido
    End If
    For indiceItem = 1 To Len(entrada)
        caractere = Mid$(entrada, indiceItem, 1)
        If caractere >= "0" And caractere <= "9" Then
            valor = valor * 10 + Asc(caractere) - Asc("0")
            If separador Then
                casas = casas + 1
            Else
                inteiros = inteiros + 1
            End If
            If casas > 2 Then
                GoTo Invalido
            End If
        ElseIf caractere = "," Or caractere = "." Then
            If separador Or inteiros = 0 Then
                GoTo Invalido
            End If
            separador = True
        Else
            GoTo Invalido
        End If
    Next indiceItem
    If separador And casas = 0 Then
        GoTo Invalido
    End If
    If casas = 1 Then
        valor = valor / CDec(10)
    End If
    If casas = 2 Then
        valor = valor / CDec(100)
    End If
    If valor > CDec(9999999999.99@) Then
        GoTo Invalido
    End If
    Dinheiro = CCur(valor)
    Exit Function

Invalido:
    Err.Raise vbObjectError + 210, , "Valor inválido. Use números positivos, até duas casas decimais e sem separador de milhar."
End Function

Public Function Inteiro(ByVal entrada As String, Optional ByVal minimo As Long = 0) As Long
    Dim indiceItem As Long, valorNumerico As Double, caractere As String

    entrada = Trim$(entrada)
    If Len(entrada) = 0 Or Len(entrada) > 10 Then
        GoTo Invalido
    End If
    For indiceItem = 1 To Len(entrada)
        caractere = Mid$(entrada, indiceItem, 1)
        If caractere < "0" Or caractere > "9" Then
            GoTo Invalido
        End If
    Next indiceItem
    valorNumerico = CDbl(entrada)
    If valorNumerico < minimo Or valorNumerico > 2147483647# Then
        GoTo Invalido
    End If
    Inteiro = CLng(valorNumerico)
    Exit Function

Invalido:
    Err.Raise vbObjectError + 211, , "Informe um número inteiro válido."
End Function

Public Function OpcionalInteiro(ByVal entrada As String) As Variant
    If Len(Trim$(entrada)) = 0 Then
        OpcionalInteiro = Null
    Else
        OpcionalInteiro = Inteiro(entrada, 1)
    End If
End Function

Public Sub ExibirErro(ByVal descricao As String)
    MsgBox descricao, vbExclamation, "SEV - Atenção"
End Sub

Public Sub CarregarOpcoes(ByVal lista As ComboBox, ByVal procedimento As String, ByVal chave As String, ByVal descricao As String)
    Dim registros As ADODB.Recordset

    Set registros = Consultar(procedimento, "@IncluirInativos", True)
    lista.Clear
    lista.AddItem "(Não informado)"
    lista.ItemData(lista.NewIndex) = 0
    Do Until registros.EOF
        lista.AddItem Texto(registros.Fields(descricao).Value) & IIf(registros.Fields("Ativo").Value, "", " [INATIVO]")
        lista.ItemData(lista.NewIndex) = CLng(registros.Fields(chave).Value)
        registros.MoveNext
    Loop
    registros.Close
    lista.ListIndex = 0
End Sub

Public Sub SelecionarOpcao(ByVal lista As ComboBox, ByVal valor As Variant)
    Dim indiceItem As Long

    lista.ListIndex = 0
    If IsNull(valor) Then
        Exit Sub
    End If
    For indiceItem = 0 To lista.ListCount - 1
        If lista.ItemData(indiceItem) = CLng(valor) Then
            lista.ListIndex = indiceItem
            Exit Sub
        End If
    Next indiceItem
    Err.Raise vbObjectError + 212, , "Referência não encontrada na lista. Atualize o cadastro."
End Sub

Public Function IDOpcional(ByVal lista As ComboBox) As Variant
    IDOpcional = Null
    If lista.ListIndex >= 0 Then
        If lista.ItemData(lista.ListIndex) <> 0 Then
            IDOpcional = lista.ItemData(lista.ListIndex)
        End If
    End If
End Function

Public Sub PopularLista(ByVal lista As ComboBox, ByVal registros As ADODB.Recordset, ByVal chave As String, ByVal nome As String, Optional ByVal vazio As Boolean = False)
    lista.Clear
    If vazio Then
        lista.AddItem "(Não informado)"
        lista.ItemData(lista.NewIndex) = 0
    End If
    Do Until registros.EOF
        lista.AddItem Texto(registros.Fields(chave).Value) & " - " & Texto(registros.Fields(nome).Value)
        lista.ItemData(lista.NewIndex) = CLng(registros.Fields(chave).Value)
        registros.MoveNext
    Loop
    If lista.ListCount > 0 Then
        lista.ListIndex = 0
    End If
    registros.Close
End Sub

Public Function CodigoLista(ByVal lista As ComboBox) As Long
    If lista.ListIndex < 0 Then
        Err.Raise vbObjectError + 220, , "Selecione uma opção na lista."
    End If
    CodigoLista = lista.ItemData(lista.ListIndex)
End Function

Public Function DataDigitada(ByVal entrada As String) As Date
    Dim partes() As String, dia As Long, mes As Long, ano As Long, resultado As Date

    partes = Split(entrada, "/")
    If UBound(partes) <> 2 Then
        GoTo Invalido
    End If
    dia = Inteiro(partes(0), 1)
    mes = Inteiro(partes(1), 1)
    ano = Inteiro(partes(2), 1900)
    If ano > 9998 Or mes > 12 Or dia > 31 Then
        GoTo Invalido
    End If
    resultado = DateSerial(ano, mes, dia)
    If Day(resultado) <> dia Or Month(resultado) <> mes Then
        GoTo Invalido
    End If
    DataDigitada = resultado
    Exit Function

Invalido:
    Err.Raise vbObjectError + 221, , "Data inválida. Use dd/mm/aaaa."
End Function

Public Function CriarCopiaSeguranca() As String
    Dim conexaoBanco As ADODB.Connection, comando As ADODB.Command
    Dim numero As Long, descricao As String
    Dim inicio As Double

    On Error GoTo Falha

    inicio = Timer
    Set conexaoBanco = AbrirConexao()
    Set comando = New ADODB.Command
    Set comando.ActiveConnection = conexaoBanco
    comando.CommandType = adCmdStoredProc
    comando.CommandText = "dbo.usp_BackupCriar"
    comando.CommandTimeout = 600
    comando.Parameters.Append comando.CreateParameter("@Token", adGUID, adParamInput, , "{" & IdentificadorSessao & "}")
    comando.Parameters.Append comando.CreateParameter("@ArquivoBackup", adVarWChar, adParamOutput, 1000)
    comando.Execute , , adExecuteNoRecords
    CriarCopiaSeguranca = CStr(comando.Parameters("@ArquivoBackup").Value)

Finalizar:
    On Error Resume Next
    Set comando = Nothing
    If Not conexaoBanco Is Nothing Then
        If conexaoBanco.State <> adStateClosed Then
            conexaoBanco.Close
        End If
    End If
    Set conexaoBanco = Nothing
    On Error GoTo 0

    If numero <> 0 Then
        Err.Raise numero, "CriarCopiaSeguranca", descricao
    End If
    Exit Function

Falha:
    numero = Err.Number
    descricao = Err.Description
    descricao = MensagemDados(conexaoBanco, descricao)
    RegistrarFalha "modDados.CriarCopiaSeguranca", "dbo.usp_BackupCriar", numero, inicio, "backup", conexaoBanco
    Resume Finalizar
End Function

Public Function MensagemDados(ByVal conexaoBanco As ADODB.Connection, ByVal original As String) As String
    Dim detalhe As ADODB.Error

    On Error GoTo Saida

    MensagemDados = "Não foi possível concluir a operação. Confira a conexão e consulte o diagnóstico."
    If conexaoBanco Is Nothing Then
        If Left$(original, 26) = "Não foi possível conectar." Then
            MensagemDados = original
        End If
        Exit Function
    End If
    For Each detalhe In conexaoBanco.Errors
        Select Case detalhe.NativeError
            Case 50000 To 50799
                ' A aplicação usa mensagens de validação explícitas nos procedimentos.
                MensagemDados = detalhe.Description
                Exit Function
            Case 2601, 2627
                MensagemDados = "Já existe um registro com esses dados. Confira o cadastro."
            Case 229, 262, 297
                MensagemDados = "A conta Windows não tem permissão para esta operação."
            Case 1205, 1222, -2
                MensagemDados = "O servidor não confirmou a operação a tempo. Confira o resultado antes de repetir."
            Case 2812, 207, 208
                MensagemDados = "Estrutura do banco incompatível. Confira a migração 007."
        End Select
    Next detalhe

Saida:
End Function
