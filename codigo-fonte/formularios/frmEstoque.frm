VERSION 5.00
Begin VB.Form frmEstoque
   Icon = "frmEstoque.frx":0000
   Caption = "SEV - Entrada e ajuste de estoque"
   ClientWidth = 10300
   ClientHeight = 4600
   ScaleWidth = 10300
   ScaleHeight = 4600
   StartUpPosition = 2
   BorderStyle = 2
   MaxButton = -1
   BeginProperty Font
      Name = "Tahoma"
      Size = 9
      Weight = 400
      Charset = 0
   EndProperty
   Begin VB.TextBox txtBusca
      Left = 300
      Top = 630
      Width = 2700
      Height = 360
      MaxLength = 150
   End
   Begin VB.CommandButton cmdPesquisar
      Left = 3100
      Top = 630
      Width = 1800
      Height = 390
      Caption = "Pesquisar"
   End
   Begin VB.Label lblProduto
      Left = 300
      Top = 300
      Width = 9500
      Height = 300
      Caption = "Nome ou código de barras                                 Produto"
   End
   Begin VB.ComboBox cboProduto
      Left = 5100
      Top = 630
      Width = 4700
      Height = 360
      Style = 2
      TabIndex = 0
   End
   Begin VB.Label lblTipo
      Left = 300
      Top = 1300
      Width = 4300
      Height = 300
      Caption = "Movimentação"
   End
   Begin VB.ComboBox cboTipo
      Left = 300
      Top = 1630
      Width = 4300
      Height = 360
      Style = 2
      TabIndex = 1
   End
   Begin VB.Label lblQuantidade
      Left = 5300
      Top = 1300
      Width = 4300
      Height = 300
      Caption = "Quantidade (unidades)"
   End
   Begin VB.TextBox txtQuantidade
      Left = 5300
      Top = 1630
      Width = 4300
      Height = 390
      Text = ""
      MaxLength = 150
      TabIndex = 2
   End
   Begin VB.Label lblMotivo
      Left = 300
      Top = 2300
      Width = 9500
      Height = 300
      Caption = "Motivo obrigatório"
   End
   Begin VB.TextBox txtMotivo
      MultiLine = -1
      ScrollBars = 2
      Left = 300
      Top = 2630
      Width = 9500
      Height = 390
      Text = ""
      MaxLength = 150
      TabIndex = 3
   End
   Begin VB.CommandButton cmdGravar
      Left = 300
      Top = 3500
      Width = 2700
      Height = 480
      Caption = "Registrar movimento"
      TabIndex = 4
   End
   Begin VB.CommandButton cmdFechar
      Left = 7200
      Top = 3500
      Width = 1900
      Height = 480
      Caption = "Fechar"
      TabIndex = 5
   End
End
Attribute VB_Name = "frmEstoque"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mVisualPronto As Boolean
Private mEstadoInicial As String

Private mSaldoEstoque As Double
Private mSaldoValido As Boolean

Private Sub Form_Load()
    On Error GoTo Falha

    PrepararVisual Me
    mVisualPronto = True
    OrganizarVisual Me
    PopularLista cboProduto, Consultar("dbo.usp_ProdutosListar"), "ProdutoID", "Nome"
    cboTipo.AddItem "Entrada / acréscimo"
    cboTipo.AddItem "Saída / redução"
    cboTipo.ListIndex = 0
    mEstadoInicial = EstadoEdicao(Me)
    Exit Sub

Falha:
    ExibirErro Err.Description
End Sub

' A quantidade é sempre positiva. Entrada ou saída determina o sinal no banco,
' e o motivo acompanha o movimento para conferência posterior.
Private Sub cmdGravar_Click()
    Dim registros As ADODB.Recordset

    On Error GoTo Falha

    If Len(Trim$(txtMotivo.Text)) = 0 Then
        Err.Raise vbObjectError + 320, , "Informe o motivo."
    End If
    If MsgBox("Confirmar esta movimentação de estoque?", vbYesNo + vbQuestion, "SEV") <> vbYes Then
        Exit Sub
    End If
    ' A previsão da tela pode estar desatualizada. O banco confere o saldo sob bloqueio.
    Set registros = Consultar("dbo.usp_EstoqueMovimentar", _
        "@ProdutoID", CodigoLista(cboProduto), _
        "@Tipo", IIf(cboTipo.ListIndex = 0, "E", "S"), _
        "@Quantidade", Inteiro(txtQuantidade.Text, 1), _
        "@Motivo", Trim$(txtMotivo.Text))
    MsgBox "Movimentação registrada. Saldo: " & Texto(registros.Fields("EstoqueAtual").Value), vbInformation, "SEV - Confirmação"
    mSaldoEstoque = CDbl(registros.Fields("EstoqueAtual").Value)
    registros.Close
    txtQuantidade.Text = ""
    txtMotivo.Text = ""
    Exit Sub

Falha:
    ExibirErro Err.Description
End Sub

Private Sub cmdFechar_Click()
    Unload Me
End Sub

Private Sub Form_Resize()
    If mVisualPronto And Me.WindowState <> vbMinimized Then
        OrganizarVisual Me
    End If
End Sub

' Atualiza a lista de produtos disponíveis para o ajuste conforme a pesquisa.
Private Sub cmdPesquisar_Click()
    On Error GoTo Falha

    mSaldoValido = False
    PopularLista cboProduto, Consultar("dbo.usp_ProdutosListar", _
        "@Busca", Trim$(txtBusca.Text), _
        "@IncluirInativos", False), "ProdutoID", "Nome"
    AtualizarPrevisao
    Exit Sub

Falha:
    ExibirErro Err.Description
End Sub

' Invalida a previsão até obter o saldo do produto selecionado.
Private Sub cboProduto_Click()
    Dim registros As ADODB.Recordset

    On Error GoTo Falha

    mSaldoValido = False
    AtualizarPrevisao
    If cboProduto.ListIndex < 0 Then
        Exit Sub
    End If
    Set registros = Consultar("dbo.usp_ProdutosObter", "@ID", CodigoLista(cboProduto))
    mSaldoEstoque = CDbl(registros.Fields("EstoqueAtual").Value)
    mSaldoValido = True
    registros.Close
    AtualizarPrevisao
    Exit Sub

Falha:
    ExibirErro Err.Description
End Sub

Private Sub cboTipo_Click()
    AtualizarPrevisao
End Sub

Private Sub txtMotivo_Change()
    AtualizarPrevisao
End Sub

Private Sub txtQuantidade_Change()
    AtualizarPrevisao
End Sub

' Mostra o efeito da quantidade sem alterar o saldo gravado. Uma entrada incompleta
' mantém a gravação desabilitada enquanto o operador digita.
Private Sub AtualizarPrevisao()
    Dim previsto As Double

    If Not mVisualPronto Then
        Exit Sub
    End If
    cmdGravar.Enabled = False
    Controls("uiSubtitulo").Caption = "Selecione um produto."
    If Not mSaldoValido Then
        Exit Sub
    End If
    Controls("uiSubtitulo").ForeColor = IIf(cboTipo.ListIndex = 0, RGB(10, 105, 79), RGB(166, 54, 33))
    Controls("uiSubtitulo").Caption = "Saldo atual  " & mSaldoEstoque & " un.   /   " & cboTipo.Text
    On Error GoTo Incompleto

    previsto = mSaldoEstoque + IIf(cboTipo.ListIndex = 0, 1, -1) * CDbl(Inteiro(txtQuantidade.Text, 1))
    cmdGravar.Enabled = (Len(Trim$(txtMotivo.Text)) > 0)
    Controls("uiSubtitulo").Caption = Controls("uiSubtitulo").Caption & "   /   Previsto  " & previsto & " un."

Incompleto:
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF3 And Shift = 0 Then
        KeyCode = 0
        cmdPesquisar_Click
        Exit Sub
    End If
    If KeyCode = vbKeyEscape And Shift = 0 Then
        KeyCode = 0
        Unload Me
        Exit Sub
    End If
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If Not mVisualPronto Then
        Exit Sub
    End If
    If Not PodeDescartar(Me, mEstadoInicial) Then
        Cancel = 1
    End If
End Sub
