VERSION 5.00
Begin VB.Form frmConsultas
   Icon = "frmConsultas.frx":0000
   Caption = "SEV - Histórico, relatórios e auditoria"
   ClientWidth = 13800
   ClientHeight = 9900
   ScaleWidth = 13800
   ScaleHeight = 9900
   StartUpPosition = 2
   BorderStyle = 2
   MaxButton = -1
   BeginProperty Font
      Name = "Tahoma"
      Size = 9
      Weight = 400
      Charset = 0
   EndProperty
   Begin VB.CommandButton cmdAnterior
      Caption = "&Anterior"
      Enabled = 0
      Width = 1500
      Height = 405
   End
   Begin VB.CommandButton cmdProxima
      Caption = "&Próxima"
      Enabled = 0
      Width = 1500
      Height = 405
   End
   Begin VB.Label lblTipo
      Left = 300
      Top = 200
      Width = 4500
      Height = 300
      Caption = "Consulta"
   End
   Begin VB.ComboBox cboTipo
      Left = 300
      Top = 530
      Width = 4500
      Height = 360
      Style = 2
      TabIndex = 0
   End
   Begin VB.Label lblInicio
      Left = 5300
      Top = 200
      Width = 2300
      Height = 300
      Caption = "De (dd/mm/aaaa)"
   End
   Begin VB.TextBox txtInicio
      Left = 5300
      Top = 530
      Width = 2300
      Height = 390
      Text = ""
      MaxLength = 150
      TabIndex = 1
   End
   Begin VB.Label lblFim
      Left = 8100
      Top = 200
      Width = 2300
      Height = 300
      Caption = "Até (dd/mm/aaaa)"
   End
   Begin VB.TextBox txtFim
      Left = 8100
      Top = 530
      Width = 2300
      Height = 390
      Text = ""
      MaxLength = 150
      TabIndex = 2
   End
   Begin VB.CommandButton cmdPesquisar
      Left = 10900
      Top = 530
      Width = 2000
      Height = 480
      Caption = "Consultar"
      TabIndex = 3
   End
   Begin VB.ListBox lstResultado
      IntegralHeight = 0
      Left = 300
      Top = 1300
      Width = 13000
      Height = 4000

      TabIndex = 4
   End
   Begin VB.TextBox txtDetalhes
      Left = 300
      Top = 5500
      Width = 13000
      Height = 1300
      MultiLine = -1
      ScrollBars = 3
      Locked = -1
      Text = ""
      TabIndex = 5
   End
   Begin VB.Label lblVenda
      Left = 300
      Top = 7200
      Width = 2000
      Height = 300
      Caption = "Código da venda"
   End
   Begin VB.TextBox txtVenda
      Left = 300
      Top = 7530
      Width = 2000
      Height = 390
      Text = ""
      MaxLength = 150
      TabIndex = 6
   End
   Begin VB.Label lblCaixa
      Left = 2700
      Top = 7200
      Width = 5000
      Height = 300
      Caption = "Caixa aberto para estorno"
   End
   Begin VB.ComboBox cboCaixa
      Left = 2700
      Top = 7530
      Width = 5000
      Height = 360
      Style = 2
      TabIndex = 7
   End
   Begin VB.Label lblMotivo
      Left = 300
      Top = 8100
      Width = 7400
      Height = 300
      Caption = "Motivo do cancelamento"
   End
   Begin VB.TextBox txtMotivo
      Left = 300
      Top = 8430
      Width = 7400
      Height = 390
      Text = ""
      MaxLength = 150
      TabIndex = 9
   End
   Begin VB.CommandButton cmdCancelarVenda
      Left = 8300
      Top = 8430
      Width = 2600
      Height = 480
      Caption = "Cancelar venda"
      TabIndex = 10
   End
   Begin VB.CommandButton cmdItens
      Left = 8300
      Top = 7530
      Width = 3800
      Height = 480
      Caption = "Ver itens / pagamentos"
      TabIndex = 8
   End
   Begin VB.CommandButton cmdExportar
      Left = 300
      Top = 9150
      Width = 2200
      Height = 480
      Caption = "Exportar CSV"
      TabIndex = 11
   End
End
Attribute VB_Name = "frmConsultas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mVisualPronto As Boolean
Private mInicial As String

Private mDados As ADODB.Recordset
Private mPodeCancelar As Boolean
Private mPagina As Long
Private mSituacao As String
Private Sub Form_Load()
    On Error GoTo Falha
    PrepararVisual Me
    mVisualPronto = True
    OrganizarVisual Me
    cboTipo.AddItem "VENDAS": cboTipo.AddItem "RESUMO": cboTipo.AddItem "VENDEDOR"
    If PerfilAtual <> "Vendedor" Then cboTipo.AddItem "PRODUTOS_SERVICOS"
    cboTipo.AddItem "ESTOQUE": cboTipo.AddItem "MINIMO": cboTipo.AddItem "CAIXA"
    If PerfilAtual <> "Vendedor" Then cboTipo.AddItem "AUDITORIA"
    cmdExportar.Enabled = False
    cmdCancelarVenda.Enabled = False
    cboTipo.ListIndex = 0
    txtInicio.Text = Format$(Date, "dd/mm/yyyy"): txtFim.Text = txtInicio.Text
    PopularLista cboCaixa, Consultar("dbo.usp_CaixasListar"), "CaixaID", "Terminal"
    Dim perfis As ADODB.Recordset
    Set perfis = Consultar("dbo.usp_PerfisListar")
    Do Until perfis.EOF
        If Texto(perfis.Fields("Nome").Value) = PerfilAtual Then mPodeCancelar = CBool(perfis.Fields("PodeCancelarVenda").Value) And cboCaixa.ListCount > 0
        perfis.MoveNext
    Loop
    perfis.Close
    AcoesVenda
    mInicial = EstadoEdicao(Me)
    Exit Sub
Falha: ExibirErro Err.Description
End Sub
Private Sub Mostrar(ByVal rs As ADODB.Recordset)
    Dim linha As String, f As ADODB.Field
    lstResultado.Clear: txtDetalhes.Text = ""
    cmdAnterior.Enabled = False: cmdProxima.Enabled = False
    Controls("uiLinhas").Caption = CStr(rs.RecordCount) & " registro(s) na consulta"
    For Each f In rs.Fields
        linha = linha & Coluna(f.Name, LarguraCampo(f))
    Next f
    lstResultado.AddItem linha
    Do Until rs.EOF
        linha = ""
        For Each f In rs.Fields
            If f.Type = adCurrency Or f.Type = adNumeric Or f.Type = adDecimal Then
                linha = linha & Coluna(Format$(f.Value, "#,##0.00"), LarguraCampo(f), True)
            Else
                linha = linha & Coluna(Texto(f.Value), LarguraCampo(f))
            End If
        Next f
        lstResultado.AddItem linha
        rs.MoveNext
    Loop
    If rs.RecordCount > 0 Then rs.MoveFirst
    If rs.RecordCount = 0 Then txtDetalhes.Text = "Nenhum registro encontrado no período."
    cmdExportar.Enabled = (rs.RecordCount > 0)
    Set mDados = rs
    AtualizarRolagem Me
End Sub
Private Function LarguraCampo(ByVal campo As ADODB.Field) As Long
    Select Case campo.Name
        Case "VendaID", "CaixaID", "ProdutoID", "Codigo": LarguraCampo = 9
        Case "DataVenda", "DataMovimento", "DataAcao", "NumeroVenda": LarguraCampo = 20
        Case "Status": LarguraCampo = 11
        Case "Nome", "Vendedor", "DescricaoItem", "Descricao", "Motivo", "Detalhes": LarguraCampo = 23
        Case Else: LarguraCampo = 18
    End Select
End Function

Private Sub cmdPesquisar_Click()
    BuscarPagina 1
End Sub

Private Sub cmdAnterior_Click()
    If mPagina > 1 Then BuscarPagina mPagina - 1
End Sub

Private Sub cmdProxima_Click()
    BuscarPagina mPagina + 1
End Sub

Private Sub BuscarPagina(ByVal pagina As Long)
    Dim rs As ADODB.Recordset, paginada As Boolean
    On Error GoTo Falha
    If cboTipo.Text = "PRODUTOS_SERVICOS" Then
        Set rs = Consultar("dbo.usp_RelatorioItens", "@Inicio", DataDigitada(txtInicio.Text), "@Fim", DataDigitada(txtFim.Text))
    Else
        Select Case cboTipo.Text
            Case "VENDAS", "CAIXA", "ESTOQUE", "AUDITORIA": paginada = True
        End Select
        Set rs = Consultar("dbo.usp_ConsultaOperacional", "@Tipo", cboTipo.Text, "@Inicio", DataDigitada(txtInicio.Text), "@Fim", DataDigitada(txtFim.Text), "@Pagina", pagina)
    End If
    If rs.EOF And pagina > 1 Then
        rs.Close
        cmdProxima.Enabled = False
        Exit Sub
    End If
    mPagina = pagina
    txtVenda.Text = ""
    Mostrar rs
    cmdAnterior.Enabled = (pagina > 1)
    cmdProxima.Enabled = paginada And rs.RecordCount = 1000
    If paginada Then Controls("uiLinhas").Caption = "Página " & pagina & "  /  " & rs.RecordCount & " registro(s)  /  CSV desta página"
    Exit Sub
Falha: ExibirErro Err.Description
End Sub

Private Sub ReiniciarPagina()
    cmdAnterior.Enabled = False: cmdProxima.Enabled = False
    cmdExportar.Enabled = False
    lstResultado.Clear
    txtVenda.Text = ""
    txtDetalhes.Text = ""
    Controls("uiLinhas").Caption = "Pressione F3 para aplicar os filtros."
End Sub

Private Sub cboTipo_Click()
    ReiniciarPagina
End Sub

Private Sub txtInicio_Change()
    ReiniciarPagina
End Sub

Private Sub txtFim_Change()
    ReiniciarPagina
End Sub

Private Sub lstResultado_Click()
    Dim campo As ADODB.Field, detalhes As String
    If lstResultado.ListIndex < 1 Then Exit Sub
    mDados.MoveFirst
    mDados.Move lstResultado.ListIndex - 1
    For Each campo In mDados.Fields
        detalhes = detalhes & campo.Name & ": " & Texto(campo.Value) & vbCrLf
    Next campo
    txtDetalhes.Text = detalhes
    If mDados.Fields(0).Name = "VendaID" Then
        txtVenda.Text = Texto(mDados.Fields("VendaID").Value)
        mSituacao = Texto(mDados.Fields("Status").Value)
        AcoesVenda
    End If
End Sub

Private Sub AcoesVenda()
    cmdItens.Enabled = Len(Trim$(txtVenda.Text)) > 0
    cmdCancelarVenda.Enabled = mPodeCancelar And cmdItens.Enabled And mSituacao <> "CANCELADA" And _
        Len(Trim$(txtMotivo.Text)) > 0 And cboCaixa.ListIndex >= 0
End Sub

Private Sub txtVenda_Change()
    mSituacao = ""
    AcoesVenda
End Sub

Private Sub txtMotivo_Change()
    AcoesVenda
End Sub

Private Sub cmdItens_Click()
    Dim rs As ADODB.Recordset, linha As String, f As ADODB.Field
    On Error GoTo Falha
    Mostrar Consultar("dbo.usp_ConsultaOperacional", "@Tipo", "ITENS", "@Inicio", Date, "@Fim", Date, "@ID", Inteiro(txtVenda.Text, 1))
    Set rs = Consultar("dbo.usp_ConsultaOperacional", "@Tipo", "PAGAMENTOS", "@Inicio", Date, "@Fim", Date, "@ID", Inteiro(txtVenda.Text, 1))
    linha = "Pagamentos:" & vbCrLf
    Do Until rs.EOF
        For Each f In rs.Fields
            linha = linha & f.Name & ": " & Texto(f.Value) & " | "
        Next f
        linha = linha & vbCrLf: rs.MoveNext
    Loop
    txtDetalhes.Text = linha
    rs.Close
    Exit Sub
Falha: ExibirErro Err.Description
End Sub
Private Sub cmdCancelarVenda_Click()
    Dim rs As ADODB.Recordset
    On Error GoTo Falha
    If Len(Trim$(txtMotivo.Text)) = 0 Then Err.Raise vbObjectError + 322, , "Informe a justificativa."
    If MsgBox("Cancelar a venda " & txtVenda.Text & " e registrar estornos? A devolução financeira externa deve ser feita manualmente.", vbYesNo + vbQuestion, "SEV") <> vbYes Then Exit Sub
    Set rs = Consultar("dbo.usp_CancelarVenda", "@VendaID", Inteiro(txtVenda.Text, 1), "@CaixaEstornoID", CodigoLista(cboCaixa), "@Motivo", Trim$(txtMotivo.Text))
    mSituacao = "CANCELADA"
    txtMotivo.Text = ""
    rs.Close: MsgBox "Venda cancelada.", vbInformation
    cmdPesquisar_Click
    Exit Sub
Falha: ExibirErro Err.Description
End Sub
Private Sub cmdExportar_Click()
    Dim fluxo As ADODB.Stream, conteudo As String, linha As String, valor As String
    Dim f As ADODB.Field, caminho As String, primeiro As Boolean
    On Error GoTo Falha
    If mDados Is Nothing Then Err.Raise vbObjectError + 1, , "Faça uma consulta primeiro."
    caminho = InputBox("Caminho completo do arquivo CSV:", "Exportar", App.Path & "\Consulta_" & Format$(Now, "yyyymmdd_hhnnss") & ".csv")
    If Len(caminho) = 0 Then Exit Sub
    If Len(Dir$(caminho)) > 0 Then
        If MsgBox("Substituir o arquivo existente?", vbYesNo + vbQuestion) <> vbYes Then Exit Sub
    End If
    For Each f In mDados.Fields
        conteudo = conteudo & Chr$(34) & Replace(f.Name, Chr$(34), Chr$(34) & Chr$(34)) & Chr$(34) & ";"
    Next f
    conteudo = conteudo & vbCrLf
    If mDados.RecordCount > 0 Then mDados.MoveFirst
    Do Until mDados.EOF
        linha = ""
        For Each f In mDados.Fields
            valor = Texto(f.Value)
            If Len(valor) > 0 Then
                If InStr("=+-@", Left$(LTrim$(valor), 1)) > 0 Or AscW(Left$(valor, 1)) < 32 Then valor = "'" & valor
            End If
            linha = linha & Chr$(34) & Replace(valor, Chr$(34), Chr$(34) & Chr$(34)) & Chr$(34) & ";"
        Next f
        conteudo = conteudo & linha & vbCrLf
        mDados.MoveNext
    Loop
    If mDados.RecordCount > 0 Then mDados.MoveFirst
    Set fluxo = New ADODB.Stream
    fluxo.Type = adTypeText: fluxo.Charset = "utf-8": fluxo.Open
    fluxo.WriteText conteudo: fluxo.SaveToFile caminho, adSaveCreateOverWrite: fluxo.Close
    MsgBox "Consulta exportada.", vbInformation, "SEV - Confirmação"
    Exit Sub
Falha: ExibirErro Err.Description
End Sub


Private Sub Form_Resize()
    If mVisualPronto And Me.WindowState <> vbMinimized Then OrganizarVisual Me
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyEscape And Shift = 0 Then KeyCode = 0: Unload Me: Exit Sub
    If Shift <> 0 Then Exit Sub
    If KeyCode = vbKeyF3 And cmdPesquisar.Enabled Then
        KeyCode = 0
        cmdPesquisar_Click
    End If
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If Not mVisualPronto Then Exit Sub
    If Not PodeDescartar(Me, mInicial) Then Cancel = 1
End Sub
