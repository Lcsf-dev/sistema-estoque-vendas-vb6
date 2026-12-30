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
   Begin VB.CommandButton cmdRegistros
      Caption = "Abrir pasta de logs"
      Visible = 0
      Left = 0
      Top = 0
      Width = 2500
      Height = 450
   End
   Begin VB.Image uiLogo
      Picture = "frmPrincipal.frx":3AFA
      Left = 0
      Top = 0
      Width = 855
      Height = 855
   End
   Begin VB.Image uiLogoGrande
      Picture = "frmPrincipal.frx":6188
      Visible = 0
      Left = 0
      Top = 0
      Width = 1155
      Height = 1155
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

' O tempo de resposta inclui abertura da conexão, preparação ADO e consulta de diagnóstico.
Private Sub cmdTestarConexao_Click()
    Dim inicio As Double, registros As ADODB.Recordset, estado As String

    On Error GoTo Falha

    If Controls("uiDiagnostico").Visible Then
        ExibirDiagnostico ""
        Exit Sub
    End If
    inicio = Timer
    Set registros = Consultar("dbo.usp_Diagnostico")
    estado = "Conectado em " & CStr(DuracaoMs(inicio)) & " ms" & vbCrLf & _
        "Aplicativo SEV 1.3   |   Estrutura " & Format$(registros.Fields("VersaoBanco").Value, "000") & vbCrLf & _
        "SQL Server " & Texto(registros.Fields("Servidor").Value) & vbCrLf & _
        "Verificado em " & Format$(Now, "dd/mm/yyyy hh:nn:ss")
    registros.Close
    ExibirDiagnostico estado
    Exit Sub

Falha:
    ExibirDiagnostico "Conexão ou consulta indisponível. Confira sev.ini e a migração 007." & vbCrLf & "SEV 1.3  |  " & Format$(Now, "dd/mm/yyyy hh:nn:ss")
End Sub

' Alterna o painel e a área de diagnóstico sem abrir outro formulário.
Private Sub ExibirDiagnostico(ByVal estado As String)
    Dim indiceItem As Long, nome As Variant, aberto As Boolean

    aberto = (Len(estado) > 0)
    Controls("uiDiagnostico").Caption = "Diagnóstico" & vbCrLf & vbCrLf & estado
    Controls("uiDiagnostico").Visible = aberto
    cmdTestarConexao.Caption = IIf(aberto, "Voltar ao painel", "Diagnóstico")
    cmdTestarConexao.BackColor = IIf(aberto, RGB(155, 220, 240), RGB(224, 235, 249))
    DestacarMenu Me, IIf(aberto, 11, -1)
    cmdRegistros.Visible = aberto And PerfilAtual = "Administrador"
    For Each nome In Array("uiVendas", "uiMinimo", "uiAlertas", "uiRecentes", "uiOrientacao")
        Controls(CStr(nome)).Visible = Not aberto
    Next nome
    For indiceItem = 0 To 6
        Controls("uiDia" & indiceItem).Visible = Not aberto
        Controls("uiBarra" & indiceItem).Visible = Not aberto And Val(Controls("uiBarra" & indiceItem).Tag) > 0
    Next indiceItem
End Sub

' Restringe o atalho de suporte ao administrador. O acesso à pasta depende das permissões do Windows.
Private Sub cmdRegistros_Click()
    On Error GoTo Falha

    If PerfilAtual <> "Administrador" Then
        Exit Sub
    End If
    Shell "explorer.exe " & Chr$(34) & PastaLocal() & Chr$(34), vbNormalFocus
    Exit Sub

Falha:
    ExibirErro "Não foi possível abrir a pasta local."
End Sub

' Combina os sete dias do painel com amostras de vendas e estoque mínimo.
' Os limites das listas não restringem os totais do resumo.
Private Sub AtualizarDetalhes()
    Dim registros As ADODB.Recordset, indiceItem As Long, pico As Double, linha As String

    Set registros = Consultar("dbo.usp_PainelDias")
    Do Until registros.EOF
        If registros.Fields("Total").Value > pico Then
            pico = registros.Fields("Total").Value
        End If
        registros.MoveNext
    Loop
    registros.MoveFirst
    For indiceItem = 0 To 6
        Controls("uiDia" & indiceItem).Caption = Format$(registros.Fields("Dia").Value, "dd/mm") & "   " & Format$(registros.Fields("Total").Value, "#,##0.00")
        Controls("uiBarra" & indiceItem).Tag = "0"
        If pico > 0 Then
            Controls("uiBarra" & indiceItem).Tag = Str$(CDbl(registros.Fields("Total").Value) / pico)
        End If
        Controls("uiBarra" & indiceItem).Visible = (registros.Fields("Total").Value > 0)
        registros.MoveNext
    Next indiceItem
    registros.Close
    OrganizarVisual Me
    Set registros = Consultar("dbo.usp_ConsultaOperacional", "@Tipo", "VENDAS", "@Inicio", Date - 6, "@Fim", Date, "@Linhas", 5)
    For indiceItem = 1 To 5
        If registros.EOF Then
            Exit For
        End If
        linha = linha & Format$(registros.Fields("DataVenda").Value, "dd/mm hh:nn") & "  " & IIf(registros.Fields("Status").Value = "CANCELADA", "Cancelada", "R$ " & Format$(registros.Fields("TotalVenda").Value, "#,##0.00")) & vbCrLf & vbCrLf
        registros.MoveNext
    Next indiceItem
    registros.Close
    Controls("uiVendas").Caption = IIf(Len(linha) = 0, "Sem vendas em 7 dias.", linha)
    linha = ""
    Set registros = Consultar("dbo.usp_ConsultaOperacional", "@Tipo", "MINIMO", "@Inicio", Date, "@Fim", Date, "@Linhas", 5)
    For indiceItem = 1 To 5
        If registros.EOF Then
            Exit For
        End If
        linha = linha & Texto(registros.Fields("EstoqueAtual").Value) & " un.  " & Left$(Texto(registros.Fields("Nome").Value), 21) & vbCrLf & vbCrLf
        registros.MoveNext
    Next indiceItem
    registros.Close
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

' Habilita os atalhos de acordo com o perfil. Os procedimentos ainda validam a sessão a cada operação.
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

' Tenta encerrar a sessão mesmo ao sair pela janela. Se a conexão falhar,
' a validade da sessão no servidor continua limitada pelo prazo de expiração.
Private Sub Form_Unload(Cancel As Integer)
    Dim registros As ADODB.Recordset

    On Error Resume Next
    If Len(IdentificadorSessao) > 0 Then
        Set registros = Consultar("dbo.usp_Sair")
        registros.Close
    End If
    IdentificadorSessao = ""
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

' Reconsulta os indicadores após operações que podem alterar vendas, caixa ou estoque.
Private Sub AtualizarPainel()
    Dim registros As ADODB.Recordset

    On Error GoTo Falha

    ExibirDiagnostico ""
    Set registros = Consultar("dbo.usp_PainelResumo")
    Me.Controls("uiEstabelecimento").Caption = Texto(registros.Fields("Estabelecimento").Value)
    Me.Controls("uiValor0").Caption = Texto(registros.Fields("VendasHoje").Value)
    Me.Controls("uiValor1").Caption = "R$ " & Format$(registros.Fields("TotalHoje").Value, "#,##0.00")
    Me.Controls("uiValor2").Caption = Texto(registros.Fields("ProdutosNoMinimo").Value)
    Me.Controls("uiValor3").Caption = Texto(registros.Fields("CaixasAbertos").Value)
    Me.Controls("uiValor2").ForeColor = IIf(CLng(registros.Fields("ProdutosNoMinimo").Value) > 0, RGB(152, 83, 0), RGB(12, 108, 76))
    Me.Controls("uiHoje").Caption = Format$(Date, "dd/mm/yyyy")
    registros.Close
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
    If mVisualPronto And Me.WindowState <> vbMinimized Then
        OrganizarVisual Me
    End If
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyEscape Then
        KeyCode = 0
        ExibirDiagnostico ""
        Exit Sub
    End If
    If Shift = 0 And KeyCode = vbKeyF9 And cmdPDV.Enabled Then
        KeyCode = 0
        cmdPDV_Click
    End If
End Sub

' Os atalhos do painel reutilizam os eventos do menu para manter o mesmo fluxo de navegação.
Private Sub cmdOperacao_Click(Index As Integer)
    Select Case Index
        Case 0
            cmdPDV_Click
        Case 1
            cmdCaixa_Click
        Case 2
            If cmdEstoque.Enabled Then
                cmdEstoque_Click
            End If
        Case 3
            cmdConsultas_Click
    End Select
End Sub
