VERSION 5.00
Begin VB.Form frmPrincipal 
   Icon = "frmPrincipal.frx":0000
   Caption         =   "SEV - Estoque e Vendas"
   ClientHeight    =   8200
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   10200
   LinkTopic       =   "Form1"
   ScaleHeight     =   8200
   ScaleWidth      =   10200
   StartUpPosition =   2  'Windows Default
   Begin VB.CommandButton cmdOperacao
      Index = 0
      Caption = "Nova venda"
      Left = 0
      Top = 0
      Width = 2400
      Height = 450
      Style = 1
   End
   Begin VB.CommandButton cmdOperacao
      Index = 1
      Caption = "Caixa"
      Left = 0
      Top = 0
      Width = 2400
      Height = 450
      Style = 1
   End
   Begin VB.CommandButton cmdOperacao
      Index = 2
      Caption = "Estoque"
      Left = 0
      Top = 0
      Width = 2400
      Height = 450
      Style = 1
   End
   Begin VB.CommandButton cmdOperacao
      Index = 3
      Caption = "Relatórios"
      Left = 0
      Top = 0
      Width = 2400
      Height = 450
      Style = 1
   End
   Begin VB.CommandButton cmdLogs
      Caption = "Abrir pasta de logs"
      Visible = 0
      Left = 0
      Top = 0
      Width = 2500
      Height = 450
   End
   Begin VB.Image uiLogo
      Picture = "frmPrincipal.frx":3AFA
      Stretch = -1
      Left = 0
      Top = 0
      Width = 300
      Height = 300
   End
   Begin VB.CommandButton cmdTestarConexao 
      Caption         =   "Testar conexão"
      Height          =   615
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   1335
   End
   Begin VB.CommandButton cmdAbrirServicos
      Caption         =   "Cadastrar serviços"
      Height          =   615
      Left            =   240
      Top             =   1080
      Width           =   2295
      TabIndex = 1
   End
   Begin VB.CommandButton cmdCategorias
      Left = 240
      Top = 1920
      Width = 3300
      Height = 615
      Caption = "Categorias"
      TabIndex = 3
   End
   Begin VB.CommandButton cmdClientes
      Left = 240
      Top = 2760
      Width = 3300
      Height = 615
      Caption = "Clientes"
      TabIndex = 5
   End
   Begin VB.CommandButton cmdFornecedores
      Left = 240
      Top = 3600
      Width = 3300
      Height = 615
      Caption = "Fornecedores"
      TabIndex = 7
   End
   Begin VB.CommandButton cmdProdutos
      Left = 240
      Top = 4440
      Width = 3300
      Height = 615
      Caption = "Produtos"
      TabIndex = 9
   End
   Begin VB.CommandButton cmdEstoque
      Left = 4800
      Top = 300
      Width = 4800
      Height = 480
      Caption = "Entrada / ajuste de estoque"
      TabIndex = 0
   End
   Begin VB.CommandButton cmdCaixa
      Left = 4800
      Top = 1140
      Width = 4800
      Height = 480
      Caption = "Abrir / movimentar / fechar caixa"
      TabIndex = 2
   End
   Begin VB.CommandButton cmdPDV
      Left = 4800
      Top = 1980
      Width = 4800
      Height = 480
      Caption = "PDV - Nova venda"
      TabIndex = 4
   End
   Begin VB.CommandButton cmdConsultas
      Left = 4800
      Top = 2820
      Width = 4800
      Height = 480
      Caption = "Histórico, relatórios e auditoria"
      TabIndex = 6
   End
   Begin VB.CommandButton cmdUsuarios
      Left = 4800
      Top = 3660
      Width = 4800
      Height = 480
      Caption = "Usuários e permissões"
      TabIndex = 8
   End
   Begin VB.CommandButton cmdConfiguracoes
      Left = 4800
      Top = 4500
      Width = 4800
      Height = 480
      Caption = "Configurações e backup"
      TabIndex = 10
   End
   Begin VB.Label lblPainel
      Left = 300
      Top = 5520
      Width = 9300
      Height = 1320
      Caption = ""
   End
   Begin VB.CommandButton cmdAtualizarPainel
      Left = 300
      Top = 7080
      Width = 3300
      Height = 480
      Caption = "Atualizar resumo de hoje"
      TabIndex = 11
   End
End
Attribute VB_Name = "frmPrincipal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mVisualPronto As Boolean

Private Sub cmdTestarConexao_Click()
    Dim inicio As Double, rs As ADODB.Recordset, estado As String
    On Error GoTo Falha
    If Controls("uiDiagnostico").Visible Then ExibirDiagnostico "": Exit Sub
    inicio = Timer
    Set rs = Consultar("dbo.usp_Diagnostico")
    estado = "Conectado em " & CStr(DuracaoMs(inicio)) & " ms" & vbCrLf & _
        "Aplicativo SEV 1.3   |   Schema " & Format$(rs.Fields("VersaoBanco").Value, "000") & vbCrLf & _
        "SQL Server " & Texto(rs.Fields("Servidor").Value) & vbCrLf & _
        "Verificado em " & Format$(Now, "dd/mm/yyyy hh:nn:ss")
    rs.Close
    ExibirDiagnostico estado
    Exit Sub
Falha:
    ExibirDiagnostico "Conexão ou consulta indisponível. Confira sev.ini e a migração 007." & vbCrLf & "SEV 1.3  |  " & Format$(Now, "dd/mm/yyyy hh:nn:ss")
End Sub

Private Sub ExibirDiagnostico(ByVal estado As String)
    Dim i As Long, nome As Variant, aberto As Boolean
    aberto = (Len(estado) > 0)
    Controls("uiDiagnostico").Caption = "Diagnóstico" & vbCrLf & vbCrLf & estado
    Controls("uiDiagnostico").Visible = aberto
    cmdTestarConexao.Caption = IIf(aberto, "Voltar ao painel", "Diagnóstico")
    cmdTestarConexao.BackColor = IIf(aberto, RGB(155, 220, 240), RGB(224, 235, 249))
    DestacarMenu Me, IIf(aberto, 11, -1)
    cmdLogs.Visible = aberto And PerfilAtual = "Administrador"
    For Each nome In Array("uiVendas", "uiMinimo", "uiAlertas", "uiRecentes", "uiOrientacao")
        Controls(CStr(nome)).Visible = Not aberto
    Next nome
    For i = 0 To 6
        Controls("uiDia" & i).Visible = Not aberto
        Controls("uiBarra" & i).Visible = Not aberto And Val(Controls("uiBarra" & i).Tag) > 0
    Next i
End Sub

Private Sub cmdLogs_Click()
    On Error GoTo Falha
    If PerfilAtual <> "Administrador" Then Exit Sub
    Shell "explorer.exe " & Chr$(34) & PastaLocal() & Chr$(34), vbNormalFocus
    Exit Sub
Falha:
    ExibirErro "Não foi possível abrir a pasta local."
End Sub

Private Sub AtualizarDetalhes()
    Dim rs As ADODB.Recordset, i As Long, pico As Double, linha As String
    Set rs = Consultar("dbo.usp_PainelDias")
    Do Until rs.EOF
        If rs.Fields("Total").Value > pico Then pico = rs.Fields("Total").Value
        rs.MoveNext
    Loop
    rs.MoveFirst
    For i = 0 To 6
        Controls("uiDia" & i).Caption = Format$(rs.Fields("Dia").Value, "dd/mm") & "   " & Format$(rs.Fields("Total").Value, "#,##0.00")
        Controls("uiBarra" & i).Tag = "0"
        If pico > 0 Then Controls("uiBarra" & i).Tag = Str$(CDbl(rs.Fields("Total").Value) / pico)
        Controls("uiBarra" & i).Visible = (rs.Fields("Total").Value > 0)
        rs.MoveNext
    Next i
    rs.Close
    OrganizarVisual Me
    Set rs = Consultar("dbo.usp_ConsultaOperacional", "@Tipo", "VENDAS", "@Inicio", Date - 6, "@Fim", Date, "@Linhas", 5)
    For i = 1 To 5
        If rs.EOF Then Exit For
        linha = linha & Format$(rs.Fields("DataVenda").Value, "dd/mm hh:nn") & "  " & IIf(rs.Fields("Status").Value = "CANCELADA", "Cancelada", "R$ " & Format$(rs.Fields("TotalVenda").Value, "#,##0.00")) & vbCrLf & vbCrLf
        rs.MoveNext
    Next i
    rs.Close
    Controls("uiVendas").Caption = IIf(Len(linha) = 0, "Sem vendas em 7 dias.", linha)
    linha = ""
    Set rs = Consultar("dbo.usp_ConsultaOperacional", "@Tipo", "MINIMO", "@Inicio", Date, "@Fim", Date, "@Linhas", 5)
    For i = 1 To 5
        If rs.EOF Then Exit For
        linha = linha & Texto(rs.Fields("EstoqueAtual").Value) & " un.  " & Left$(Texto(rs.Fields("Nome").Value), 21) & vbCrLf & vbCrLf
        rs.MoveNext
    Next i
    rs.Close
    Controls("uiMinimo").Caption = IIf(Len(linha) = 0, "Sem alertas.", linha)
End Sub

Private Sub cmdAbrirServicos_Click()
    ExibirDiagnostico ""
    DestacarMenu Me, 8
    frmServicos.Show vbModal
    DestacarMenu Me, -1
End Sub

Private Sub cmdCategorias_Click()
    ExibirDiagnostico ""
    DestacarMenu Me, 5
    frmCategorias.Show vbModal
    DestacarMenu Me, -1
End Sub

Private Sub cmdClientes_Click()
    ExibirDiagnostico ""
    DestacarMenu Me, 6
    frmClientes.Show vbModal
    DestacarMenu Me, -1
End Sub

Private Sub cmdFornecedores_Click()
    ExibirDiagnostico ""
    DestacarMenu Me, 7
    frmFornecedores.Show vbModal
    DestacarMenu Me, -1
End Sub

Private Sub cmdProdutos_Click()
    ExibirDiagnostico ""
    DestacarMenu Me, 4
    frmProdutos.Show vbModal
    DestacarMenu Me, -1
End Sub

Private Sub cmdEstoque_Click()
    ExibirDiagnostico ""
    DestacarMenu Me, 2
    frmEstoque.Show vbModal
    DestacarMenu Me, -1
    AtualizarPainel
End Sub

Private Sub cmdCaixa_Click()
    ExibirDiagnostico ""
    DestacarMenu Me, 1
    frmCaixa.Show vbModal
    DestacarMenu Me, -1
    AtualizarPainel
End Sub

Private Sub Form_Load()
    PrepararVisual Me
    mVisualPronto = True
    OrganizarVisual Me
    AtualizarPainel
    Me.Caption = "SEV - Sistema de Estoque e Vendas | " & PerfilAtual
    cmdUsuarios.Enabled = (PerfilAtual = "Administrador")
    cmdConfiguracoes.Enabled = (PerfilAtual = "Administrador")
    cmdProdutos.Enabled = (PerfilAtual <> "Vendedor")
    cmdCategorias.Enabled = (PerfilAtual <> "Vendedor")
    cmdFornecedores.Enabled = (PerfilAtual <> "Vendedor")
    cmdClientes.Enabled = (PerfilAtual <> "Vendedor")
    cmdAbrirServicos.Enabled = (PerfilAtual <> "Vendedor")
    cmdEstoque.Enabled = (PerfilAtual <> "Vendedor")
    cmdOperacao(2).Enabled = cmdEstoque.Enabled
    OrganizarVisual Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    Dim rs As ADODB.Recordset
    On Error Resume Next
    If Len(TokenSessao) > 0 Then
        Set rs = Consultar("dbo.usp_Sair")
        rs.Close
    End If
    TokenSessao = ""
End Sub

Private Sub cmdPDV_Click()
    ExibirDiagnostico ""
    DestacarMenu Me, 0
    frmPDV.Show vbModal
    DestacarMenu Me, -1
    AtualizarPainel
End Sub

Private Sub cmdConsultas_Click()
    ExibirDiagnostico ""
    DestacarMenu Me, 3
    frmConsultas.Show vbModal
    DestacarMenu Me, -1
End Sub

Private Sub cmdUsuarios_Click()
    ExibirDiagnostico ""
    DestacarMenu Me, 9
    frmUsuarios.Show vbModal
    DestacarMenu Me, -1
End Sub

Private Sub cmdConfiguracoes_Click()
    ExibirDiagnostico ""
    DestacarMenu Me, 10
    frmConfiguracoes.Show vbModal
    DestacarMenu Me, -1
    AtualizarPainel
End Sub

Private Sub AtualizarPainel()
    Dim rs As ADODB.Recordset
    On Error GoTo Falha
    ExibirDiagnostico ""
    Set rs = Consultar("dbo.usp_PainelResumo")
    Me.Controls("uiEstabelecimento").Caption = Texto(rs.Fields("Estabelecimento").Value)
    Me.Controls("uiValor0").Caption = Texto(rs.Fields("VendasHoje").Value)
    Me.Controls("uiValor1").Caption = "R$ " & Format$(rs.Fields("TotalHoje").Value, "#,##0.00")
    Me.Controls("uiValor2").Caption = Texto(rs.Fields("ProdutosNoMinimo").Value)
    Me.Controls("uiValor3").Caption = Texto(rs.Fields("CaixasAbertos").Value)
    Me.Controls("uiValor2").ForeColor = IIf(CLng(rs.Fields("ProdutosNoMinimo").Value) > 0, RGB(152, 83, 0), RGB(12, 108, 76))
    Me.Controls("uiHoje").Caption = Format$(Date, "dd/mm/yyyy")
    rs.Close
    AtualizarDetalhes
    lblPainel.Caption = "SEV 1.3  |  " & NomeUsuarioAtual & "  |  Conectado  |  " & Format$(Now, "hh:nn:ss")
    Exit Sub
Falha:
    lblPainel.Caption = "Não foi possível atualizar o resumo: " & Err.Description
End Sub
Private Sub cmdAtualizarPainel_Click()
    AtualizarPainel
End Sub

Private Sub Form_Resize()
    If mVisualPronto And Me.WindowState <> vbMinimized Then OrganizarVisual Me
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyEscape Then KeyCode = 0: ExibirDiagnostico "": Exit Sub
    If Shift = 0 And KeyCode = vbKeyF9 And cmdPDV.Enabled Then
        KeyCode = 0
        cmdPDV_Click
    End If
End Sub

Private Sub cmdOperacao_Click(Index As Integer)
    Select Case Index
        Case 0: cmdPDV_Click
        Case 1: cmdCaixa_Click
        Case 2: If cmdEstoque.Enabled Then cmdEstoque_Click
        Case 3: cmdConsultas_Click
    End Select
End Sub
