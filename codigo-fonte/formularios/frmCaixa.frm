VERSION 5.00
Begin VB.Form frmCaixa
   Icon = "frmCaixa.frx":0000
   Caption = "SEV - Caixa"
   ClientWidth = 10300
   ClientHeight = 7600
   ScaleWidth = 10300
   ScaleHeight = 7600
   StartUpPosition = 2
   BorderStyle = 2
   MaxButton = -1
   BeginProperty Font
      Name = "Tahoma"
      Size = 9
      Weight = 400
      Charset = 0
   EndProperty
   Begin VB.Label lblTerminal
      Left = 300
      Top = 300
      Width = 4300
      Height = 300
      Caption = "Terminal para abertura"
   End
   Begin VB.ComboBox cboTerminal
      Left = 300
      Top = 630
      Width = 4300
      Height = 360
      Style = 2
      TabIndex = 0
   End
   Begin VB.Label lblInicial
      Left = 5300
      Top = 300
      Width = 4300
      Height = 300
      Caption = "Dinheiro inicial (R$)"
   End
   Begin VB.TextBox txtInicial
      Left = 5300
      Top = 630
      Width = 4300
      Height = 390
      Text = ""
      MaxLength = 150
      TabIndex = 1
   End
   Begin VB.CommandButton cmdAbrir
      Left = 300
      Top = 1200
      Width = 1900
      Height = 480
      Caption = "Abrir caixa"
      TabIndex = 2
   End
   Begin VB.Label lblCaixa
      Left = 300
      Top = 2000
      Width = 9500
      Height = 300
      Caption = "Caixas abertos"
   End
   Begin VB.ComboBox cboCaixa
      Left = 300
      Top = 2330
      Width = 9500
      Height = 360
      Style = 2
      TabIndex = 3
   End
   Begin VB.CommandButton cmdAtualizar
      Left = 300
      Top = 2900
      Width = 2700
      Height = 480
      Caption = "Atualizar / resumo"
      TabIndex = 4
   End
   Begin VB.Label lblResumo
      Left = 3300
      Top = 2900
      Width = 6300
      Height = 600
      Caption = ""
   End
   Begin VB.Label lblTipo
      Left = 300
      Top = 3700
      Width = 4300
      Height = 300
      Caption = "Movimento manual"
   End
   Begin VB.ComboBox cboTipo
      Left = 300
      Top = 4030
      Width = 4300
      Height = 360
      Style = 2
      TabIndex = 5
   End
   Begin VB.Label lblValor
      Left = 5300
      Top = 3700
      Width = 4300
      Height = 300
      Caption = "Valor (R$)"
   End
   Begin VB.TextBox txtValor
      Left = 5300
      Top = 4030
      Width = 4300
      Height = 390
      Text = ""
      MaxLength = 150
      TabIndex = 6
   End
   Begin VB.Label lblMotivo
      Left = 300
      Top = 4600
      Width = 9500
      Height = 300
      Caption = "Motivo"
   End
   Begin VB.TextBox txtMotivo
      Left = 300
      Top = 4930
      Width = 9500
      Height = 390
      Text = ""
      MaxLength = 150
      TabIndex = 7
   End
   Begin VB.CommandButton cmdMovimentar
      Left = 300
      Top = 5500
      Width = 2700
      Height = 480
      Caption = "Registrar movimento"
      TabIndex = 8
   End
   Begin VB.Label lblConferido
      Left = 300
      Top = 6300
      Width = 4300
      Height = 300
      Caption = "Dinheiro contado no fechamento (R$)"
   End
   Begin VB.TextBox txtConferido
      Left = 300
      Top = 6630
      Width = 4300
      Height = 390
      Text = ""
      MaxLength = 150
      TabIndex = 9
   End
   Begin VB.CommandButton cmdFecharCaixa
      Left = 5300
      Top = 6630
      Width = 2700
      Height = 480
      Caption = "Fechar caixa"
      TabIndex = 10
   End
End
Attribute VB_Name = "frmCaixa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mVisualPronto As Boolean
Private mEstadoInicial As String
Private mDinheiroEsperado As Currency
Private mResumoValido As Boolean

Private Sub Form_Load()
    On Error GoTo Falha

    PrepararVisual Me
    mVisualPronto = True
    OrganizarVisual Me
    PopularLista cboTerminal, Consultar("dbo.usp_TerminaisListar"), "TerminalCaixaID", "Nome"
    cboTipo.AddItem "SUPRIMENTO"
    cboTipo.AddItem "SANGRIA"
    cboTipo.ListIndex = 0
    Atualizar
    mEstadoInicial = EstadoEdicao(Me)
    Exit Sub

Falha:
    ExibirErro Err.Description
End Sub

' Invalida o resumo anterior para não autorizar movimentos com o saldo de outro caixa.
Private Sub Atualizar()
    mResumoValido = False
    lblResumo.Caption = "Nenhum caixa aberto."
    PopularLista cboCaixa, Consultar("dbo.usp_CaixasListar"), "CaixaID", "Terminal"
    EstadoCaixa
End Sub

' O saldo inicial representa dinheiro físico. O servidor impede duas aberturas no mesmo terminal.
Private Sub cmdAbrir_Click()
    Dim registros As ADODB.Recordset

    On Error GoTo Falha

    If MsgBox("Confirmar abertura com R$ " & Format$(Dinheiro(txtInicial.Text), "0.00") & "?", vbYesNo + vbQuestion, "SEV") <> vbYes Then
        Exit Sub
    End If
    Set registros = Consultar("dbo.usp_AbrirCaixa", _
        "@TerminalCaixaID", CodigoLista(cboTerminal), _
        "@SaldoInicial", Dinheiro(txtInicial.Text))
    registros.Close
    Atualizar
    txtInicial.Text = ""
    MsgBox "Caixa aberto.", vbInformation, "SEV - Confirmação"
    Exit Sub

Falha:
    ExibirErro Err.Description
End Sub

' Separa o numerário esperado dos pagamentos eletrônicos líquidos de estornos.
Private Sub cboCaixa_Click()
    Dim registros As ADODB.Recordset

    On Error GoTo Falha

    mResumoValido = False
    EstadoCaixa
    If cboCaixa.ListIndex < 0 Then
        Exit Sub
    End If
    Set registros = Consultar("dbo.usp_CaixaResumo", "@CaixaID", CodigoLista(cboCaixa))
    If Not registros.EOF Then
        mDinheiroEsperado = CCur(registros.Fields("DinheiroEsperado").Value)
        mResumoValido = True
        lblResumo.Caption = "Dinheiro esperado   R$ " & Format$(mDinheiroEsperado, "#,##0.00") & vbCrLf & _
            "PIX   R$ " & Format$(registros.Fields("PixLiquido").Value, "#,##0.00") & "    Débito   R$ " & Format$(registros.Fields("DebitoLiquido").Value, "#,##0.00") & vbCrLf & _
            "Crédito   R$ " & Format$(registros.Fields("CreditoLiquido").Value, "#,##0.00") & "    Eletrônicos   R$ " & Format$(registros.Fields("EletronicosLiquidos").Value, "#,##0.00")
        lblResumo.ForeColor = RGB(20, 43, 74)
    End If
    EstadoCaixa
    registros.Close
    Exit Sub

Falha:
    ExibirErro Err.Description
End Sub

Private Sub cmdAtualizar_Click()
    On Error GoTo Falha

    Atualizar
    Exit Sub

Falha:
    ExibirErro Err.Description
End Sub

' Suprimento e sangria recebem valores positivos. O tipo define o sentido do movimento
' e o motivo permite identificar a operação no histórico.
Private Sub cmdMovimentar_Click()
    Dim registros As ADODB.Recordset

    On Error GoTo Falha

    If MsgBox("Confirmar movimento de dinheiro?", vbYesNo + vbQuestion) <> vbYes Then
        Exit Sub
    End If
    Set registros = Consultar("dbo.usp_MovimentarCaixa", _
        "@CaixaID", CodigoLista(cboCaixa), _
        "@Tipo", cboTipo.Text, _
        "@Valor", Dinheiro(txtValor.Text), _
        "@Motivo", Trim$(txtMotivo.Text))
    registros.Close
    txtValor.Text = ""
    txtMotivo.Text = ""
    cboCaixa_Click
    MsgBox "Movimento registrado.", vbInformation, "SEV - Confirmação"
    Exit Sub

Falha:
    ExibirErro Err.Description
End Sub

' Envia a contagem física do operador, sem substituir a apuração feita no servidor.
Private Sub cmdFecharCaixa_Click()
    Dim registros As ADODB.Recordset

    On Error GoTo Falha

    If MsgBox("Encerrar este caixa com o valor contado informado?", vbYesNo + vbQuestion) <> vbYes Then
        Exit Sub
    End If
    ' O banco recalcula o saldo na transação de fechamento e registra a diferença.
    Set registros = Consultar("dbo.usp_FecharCaixa", "@CaixaID", CodigoLista(cboCaixa), "@Conferido", Dinheiro(txtConferido.Text))
    txtConferido.Text = ""
    MsgBox "Caixa fechado. Diferença: R$ " & Format$(registros.Fields("Diferenca").Value, "0.00"), vbInformation, "SEV - Confirmação"
    registros.Close
    Atualizar
    Exit Sub

Falha:
    ExibirErro Err.Description
End Sub

Private Sub Form_Resize()
    If mVisualPronto And Me.WindowState <> vbMinimized Then
        OrganizarVisual Me
    End If
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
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

' A diferença exibida é uma prévia. Só habilita o fechamento com resumo válido
' e uma contagem que possa ser interpretada como valor monetário.
Private Sub EstadoCaixa()
    Dim diferenca As Currency

    If Not mVisualPronto Then
        Exit Sub
    End If
    cmdAbrir.Enabled = (cboTerminal.ListIndex >= 0 And Len(Trim$(txtInicial.Text)) > 0)
    cmdMovimentar.Enabled = mResumoValido And Len(Trim$(txtValor.Text)) > 0 And Len(Trim$(txtMotivo.Text)) > 0
    cmdFecharCaixa.Enabled = False
    Controls("uiDiferenca").Caption = "Selecione o caixa e informe o dinheiro contado."
    Controls("uiDiferenca").ForeColor = RGB(20, 43, 74)
    If Not mResumoValido Then
        Exit Sub
    End If
    On Error GoTo Incompleto

    diferenca = Dinheiro(txtConferido.Text) - mDinheiroEsperado
    Controls("uiDiferenca").Caption = "Diferença prevista   R$ " & Format$(diferenca, "#,##0.00")
    Controls("uiDiferenca").ForeColor = IIf(diferenca = 0, RGB(10, 105, 79), RGB(154, 79, 0))
    cmdFecharCaixa.Enabled = True

Incompleto:
End Sub

Private Sub txtInicial_Change()
    EstadoCaixa
End Sub

Private Sub txtValor_Change()
    EstadoCaixa
End Sub

Private Sub txtMotivo_Change()
    EstadoCaixa
End Sub

Private Sub txtConferido_Change()
    EstadoCaixa
End Sub
