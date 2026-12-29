Attribute VB_Name = "modControles"
Option Explicit

Public Function EstadoEdicao(ByVal formulario As Form) As String
    Dim controle As Control, valor As String

    For Each controle In formulario.Controls
        valor = ""
        Select Case controle.Name
            Case "txtBusca", "chkInativos", "chkMostrar", "txtDetalhes", "txtInicio", "txtFim", "txtVenda"
                ' Filtros não alteram o cadastro.
            Case "txtSenha", "txtConfirmacao"
                valor = CStr(Len(controle.Text))
            Case Else
                If TypeOf controle Is TextBox Then
                    valor = controle.Text
                End If
                If TypeOf controle Is CheckBox Then
                    valor = CStr(controle.Value)
                End If
                If TypeOf controle Is ComboBox And (formulario.Name = "frmUsuarios" Or formulario.Name = "frmProdutos") Then
                    valor = CStr(controle.ListIndex)
                End If
        End Select
        If Len(valor) > 0 Then
            EstadoEdicao = EstadoEdicao & controle.Name & "=" & Len(valor) & ":" & valor
        End If
    Next controle
End Function

Public Function PodeDescartar(ByVal formulario As Form, ByVal estado As String) As Boolean
    PodeDescartar = (EstadoEdicao(formulario) = estado)
    If Not PodeDescartar Then
        PodeDescartar = (MsgBox("Descartar as alterações não salvas?", vbQuestion + vbYesNo + vbDefaultButton2, "SEV - Confirmar") = vbYes)
    End If
End Function

Public Sub RestaurarSelecao(ByVal lista As ListBox, ByVal codigo As Long, ByRef restaurando As Boolean)
    Dim indice As Long
    Dim numeroErro As Long, origem As String, descricao As String

    ' Alterar ListIndex pode disparar Click novamente no formulário.
    On Error GoTo Falha
    restaurando = True
    lista.ListIndex = -1
    For indice = 0 To lista.ListCount - 1
        If lista.ItemData(indice) = codigo Then
            lista.ListIndex = indice
            Exit For
        End If
    Next indice
    restaurando = False
    Exit Sub

Falha:
    numeroErro = Err.Number
    origem = Err.Source
    descricao = Err.Description
    restaurando = False
    Err.Raise numeroErro, origem, descricao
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
