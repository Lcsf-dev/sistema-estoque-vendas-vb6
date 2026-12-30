VERSION 5.00
Begin VB.Form frmProdutos
   Icon = "frmProdutos.frx":0000
   Caption = "Produtos"
   ClientWidth = 13000
   ClientHeight = 9000
   ScaleWidth = 13000
   ScaleHeight = 9000
   StartUpPosition = 2
   BorderStyle = 2
   MaxButton = -1
   BeginProperty Font
      Name = "Tahoma"
      Size = 9
      Weight = 400
      Charset = 0
   EndProperty
   Begin VB.Label lblPesquisa
      Left = 300
      Top = 240
      Width = 4800
      Height = 300
      Caption = "Pesquisa por nome (até 500 resultados)"
   End
   Begin VB.TextBox txtBusca
      Left = 300
      Top = 600
      Width = 3300
      Height = 360
      Text = ""
      MaxLength = 150
      TabIndex = 0
   End
   Begin VB.CommandButton cmdPesquisar
      Left = 3750
      Top = 600
      Width = 1500
      Height = 360
      Caption = "Pesquisar"
      TabIndex = 1
   End
   Begin VB.CheckBox chkInativos
      Left = 300
      Top = 1050
      Width = 4500
      Height = 300
      Caption = "Incluir inativos"
      TabIndex = 2
   End
   Begin VB.ListBox lstRegistros
      IntegralHeight = 0
      Left = 300
      Top = 1500
      Width = 4900
      Height = 5400
      TabIndex = 4
   End
   Begin VB.Label lblRegistro
      Left = 5700
      Top = 240
      Width = 6000
      Height = 360
      Caption = "Novo cadastro"
   End
   Begin VB.Label lblNome
      Left = 5700
      Top = 800
      Width = 6200
      Height = 270
      Caption = "Nome"
   End
   Begin VB.TextBox txtNome
      Left = 5700
      Top = 1100
      Width = 6200
      Height = 360
      Text = ""
      MaxLength = 150
      TabIndex = 3
   End
   Begin VB.Label lblCodigoBarras
      Left = 5700
      Top = 1600
      Width = 6200
      Height = 270
      Caption = "Código de barras"
   End
   Begin VB.TextBox txtCodigoBarras
      Left = 5700
      Top = 1900
      Width = 6200
      Height = 360
      Text = ""
      MaxLength = 50
      TabIndex = 5
   End
   Begin VB.Label lblCategoriaID
      Left = 5700
      Top = 2400
      Width = 6200
      Height = 270
      Caption = "Categoria"
   End
   Begin VB.ComboBox txtCategoriaID
      Left = 5700
      Top = 2700
      Width = 6200
      Height = 360
      Style = 2
      TabIndex = 6
   End
   Begin VB.Label lblFornecedorID
      Left = 5700
      Top = 3200
      Width = 6200
      Height = 270
      Caption = "Fornecedor principal"
   End
   Begin VB.ComboBox txtFornecedorID
      Left = 5700
      Top = 3500
      Width = 6200
      Height = 360
      Style = 2
      TabIndex = 7
   End
   Begin VB.Label lblPrecoCusto
      Left = 5700
      Top = 4000
      Width = 6200
      Height = 270
      Caption = "Preço de custo"
   End
   Begin VB.TextBox txtPrecoCusto
      Left = 5700
      Top = 4300
      Width = 6200
      Height = 360
      Text = ""
      MaxLength = 20
      TabIndex = 8
   End
   Begin VB.Label lblPrecoVenda
      Left = 5700
      Top = 4800
      Width = 6200
      Height = 270
      Caption = "Preço de venda"
   End
   Begin VB.TextBox txtPrecoVenda
      Left = 5700
      Top = 5100
      Width = 6200
      Height = 360
      Text = ""
      MaxLength = 20
      TabIndex = 9
   End
   Begin VB.Label lblEstoqueMinimo
      Left = 5700
      Top = 5600
      Width = 6200
      Height = 270
      Caption = "Estoque mínimo"
   End
   Begin VB.TextBox txtEstoqueMinimo
      Left = 5700
      Top = 5900
      Width = 6200
      Height = 360
      Text = ""
      MaxLength = 10
      TabIndex = 10
   End
   Begin VB.CommandButton cmdSalvar
      Left = 300
      Top = 7400
      Width = 2850
      Height = 540
      Caption = "Salvar"
      TabIndex = 11
   End
   Begin VB.CommandButton cmdNovo
      Left = 3400
      Top = 7400
      Width = 2850
      Height = 540
      Caption = "Novo"
      TabIndex = 12
   End
   Begin VB.CommandButton cmdSituacao
      Left = 6500
      Top = 7400
      Width = 2850
      Height = 540
      Caption = "Ativar / desativar"
      TabIndex = 13
   End
   Begin VB.CommandButton cmdFechar
      Left = 9600
      Top = 7400
      Width = 2850
      Height = 540
      Caption = "Fechar"
      TabIndex = 14
   End
   Begin VB.Label lblSaldo
      Left = 5700
      Top = 6600
      Width = 6200
      Height = 540
      Caption = "Estoque atual: 0. Use Entrada / ajuste para movimentar."
   End
End
Attribute VB_Name = "frmProdutos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mVisualPronto As Boolean
Private mEstadoInicial As String
Private mRestaurandoSelecao As Boolean

Private mCodigoRegistro As Long
Private mVersaoRegistro As Variant
Private mAtivo As Boolean

' Inclui opções inativas para identificar vínculos antigos ao abrir um produto existente.
Private Sub Form_Load()
    On Error GoTo Falha

    PrepararVisual Me
    mVisualPronto = True
    OrganizarVisual Me
    CarregarOpcoes txtCategoriaID, "dbo.usp_CategoriasListar", "CategoriaID", "Nome"
    CarregarOpcoes txtFornecedorID, "dbo.usp_FornecedoresListar", "FornecedorID", "NomeRazao"
    NovoRegistro
    Pesquisar
    mEstadoInicial = EstadoEdicao(Me)
    Exit Sub

Falha:
    ExibirErro Err.Description
End Sub

' O saldo exibido vem da consulta. Alterações de quantidade pertencem ao fluxo de estoque.
Private Sub Pesquisar()
    Dim registros As ADODB.Recordset

    Set registros = Consultar("dbo.usp_ProdutosListar", _
        "@Busca", Trim$(txtBusca.Text), _
        "@IncluirInativos", CBool(chkInativos.Value))
    lstRegistros.Clear
    lstRegistros.ToolTipText = "Selecione uma linha para ver os dados completos."
    Do Until registros.EOF
        lstRegistros.AddItem Coluna(CStr(registros.Fields("ProdutoID").Value), 5) & Coluna(Texto(registros.Fields("Nome").Value), 15) & IIf(registros.Fields("Ativo").Value, "Ativo  ", "Inativo") & "  " & Coluna(Texto(registros.Fields("EstoqueAtual").Value), 8, True)
        lstRegistros.ItemData(lstRegistros.NewIndex) = CLng(registros.Fields("ProdutoID").Value)
        registros.MoveNext
    Loop
    registros.Close
    Controls("uiColunas").Caption = IIf(lstRegistros.ListCount = 0, "Nenhum registro encontrado.", Coluna("Cód.", 5) & Coluna("Nome", 15) & Coluna("Estado", 7) & Coluna("Saldo", 8, True))
    AtualizarRolagem Me
End Sub

Private Sub cmdPesquisar_Click()
    On Error GoTo Falha

    Pesquisar
    Exit Sub

Falha:
    ExibirErro Err.Description
End Sub

' Reposiciona categoria e fornecedor pelos códigos armazenados, mesmo se a ordem das listas mudar.
' Ao recusar o descarte, preserva o produto que estava em edição.
Private Sub lstRegistros_Click()
    Dim registros As ADODB.Recordset

    On Error GoTo Falha

    If mRestaurandoSelecao Or lstRegistros.ListIndex < 0 Then
        Exit Sub
    End If
    If Not PodeDescartar(Me, mEstadoInicial) Then
        RestaurarSelecao lstRegistros, mCodigoRegistro, mRestaurandoSelecao
        Exit Sub
    End If
    Set registros = Consultar("dbo.usp_ProdutosObter", "@ID", lstRegistros.ItemData(lstRegistros.ListIndex))
    If registros.EOF Then
        Err.Raise vbObjectError + 1, , "Registro não encontrado."
    End If
    mCodigoRegistro = CLng(registros.Fields("ProdutoID").Value)
    mVersaoRegistro = registros.Fields("Versao").Value
    mAtivo = CBool(registros.Fields("Ativo").Value)
    ConfigurarSituacao cmdSituacao, lblRegistro, mCodigoRegistro, mAtivo
    txtNome.Text = Texto(registros.Fields("Nome").Value)
    txtCodigoBarras.Text = Texto(registros.Fields("CodigoBarras").Value)
    SelecionarOpcao txtCategoriaID, registros.Fields("CategoriaID").Value
    SelecionarOpcao txtFornecedorID, registros.Fields("FornecedorID").Value
    txtPrecoCusto.Text = Texto(registros.Fields("PrecoCusto").Value)
    txtPrecoVenda.Text = Texto(registros.Fields("PrecoVenda").Value)
    txtEstoqueMinimo.Text = Texto(registros.Fields("EstoqueMinimo").Value)
    lblSaldo.Caption = "Estoque atual: " & Texto(registros.Fields("EstoqueAtual").Value) & ". Use Entrada / ajuste para movimentar."
    lblRegistro.Caption = "Código " & CStr(mCodigoRegistro) & IIf(mAtivo, " - ativo", " - inativo")
    registros.Close
    mEstadoInicial = EstadoEdicao(Me)
    Exit Sub

Falha:
    NovoRegistro
    ExibirErro Err.Description
End Sub

' As referências opcionais sem seleção são enviadas como nulas. Preços e estoque mínimo
' pertencem ao cadastro, enquanto o saldo atual só muda por movimentação.
Private Sub cmdSalvar_Click()
    Dim registros As ADODB.Recordset

    On Error GoTo Falha

    If Len(Trim$(txtNome.Text)) = 0 Then
        Err.Raise vbObjectError + 2, , "Informe o nome."
    End If
    cmdSalvar.Enabled = False
    ' A versão lida na pesquisa evita sobrescrever outra edição. O gatilho audita a alteração.
    Set registros = Consultar("dbo.usp_ProdutosSalvar", "@ID", mCodigoRegistro, "@Versao", mVersaoRegistro, _
        "@Nome", txtNome.Text, _
        "@CodigoBarras", txtCodigoBarras.Text, _
        "@CategoriaID", IDOpcional(txtCategoriaID), _
        "@FornecedorID", IDOpcional(txtFornecedorID), _
        "@PrecoCusto", Dinheiro(txtPrecoCusto.Text), _
        "@PrecoVenda", Dinheiro(txtPrecoVenda.Text), _
        "@EstoqueMinimo", Inteiro(txtEstoqueMinimo.Text))
    MsgBox "Cadastro salvo. Código: " & CStr(registros.Fields("ID").Value), vbInformation, "SEV"
    registros.Close
    cmdSalvar.Enabled = True
    NovoRegistro
    Pesquisar
    Exit Sub

Falha:
    cmdSalvar.Enabled = True
    ExibirErro Err.Description
End Sub

' A mudança de disponibilidade exige a versão atual e preserva os itens de vendas anteriores.
Private Sub cmdSituacao_Click()
    Dim registros As ADODB.Recordset

    On Error GoTo Falha

    If mCodigoRegistro = 0 Then
        Err.Raise vbObjectError + 3, , "Selecione um registro na lista."
    End If
    If Not PodeDescartar(Me, mEstadoInicial) Then
        Exit Sub
    End If
    If MsgBox(IIf(mAtivo, "Desativar", "Ativar") & " este cadastro?", vbQuestion + vbYesNo, "SEV") <> vbYes Then
        Exit Sub
    End If
    Set registros = Consultar("dbo.usp_ProdutosSituacao", _
        "@ID", mCodigoRegistro, _
        "@Ativo", Not mAtivo, _
        "@Versao", mVersaoRegistro)
    registros.Close
    NovoRegistro
    Pesquisar
    Exit Sub

Falha:
    ExibirErro Err.Description
End Sub

' Reinicia o código, a versão e as referências opcionais antes de cadastrar outro produto.
Private Sub NovoRegistro()
    mCodigoRegistro = 0
    mVersaoRegistro = Null
    mAtivo = True
    ConfigurarSituacao cmdSituacao, lblRegistro, mCodigoRegistro, mAtivo
    lblRegistro.Caption = "Novo cadastro"
    lblSaldo.Caption = "Estoque atual: 0. Use Entrada / ajuste para movimentar."
    txtNome.Text = ""
    txtCodigoBarras.Text = ""
    txtCategoriaID.ListIndex = 0
    txtFornecedorID.ListIndex = 0
    txtPrecoCusto.Text = "0"
    txtPrecoVenda.Text = "0"
    txtEstoqueMinimo.Text = "0"
    mEstadoInicial = EstadoEdicao(Me)
End Sub

Private Sub cmdNovo_Click()
    If Not PodeDescartar(Me, mEstadoInicial) Then
        Exit Sub
    End If
    lstRegistros.ListIndex = -1
    NovoRegistro
End Sub

Private Sub cmdFechar_Click()
    Unload Me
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
    If Shift <> 0 Then
        Exit Sub
    End If
    If KeyCode = vbKeyF3 And cmdPesquisar.Enabled Then
        KeyCode = 0
        cmdPesquisar_Click
    End If
    If KeyCode = vbKeyF2 And cmdSalvar.Enabled Then
        KeyCode = 0
        cmdSalvar_Click
    End If
    If KeyCode = vbKeyF4 And cmdNovo.Enabled Then
        KeyCode = 0
        cmdNovo_Click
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
