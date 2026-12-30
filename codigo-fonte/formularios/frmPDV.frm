VERSION 5.00
Begin VB.Form frmPDV
   Icon = "frmPDV.frx":0000
   Caption = "SEV - Venda de produtos e serviços"
   ClientWidth = 13400
   ClientHeight = 9750
   ScaleWidth = 13400
   ScaleHeight = 9750
   StartUpPosition = 2
   BorderStyle = 2
   MaxButton = -1
   BeginProperty Font
      Name = "Tahoma"
      Size = 9
      Weight = 400
      Charset = 0
   EndProperty
   Begin VB.Label lblCaixa
      Left = 300
      Top = 200
      Width = 6000
      Height = 300
      Caption = "Caixa aberto"
   End
   Begin VB.ComboBox cboCaixa
      Left = 300
      Top = 530
      Width = 6000
      Height = 360
      Style = 2
      TabIndex = 0
   End
   Begin VB.Label lblCliente
      Left = 6800
      Top = 200
      Width = 6000
      Height = 300
      Caption = "Cliente (opcional)"
   End
   Begin VB.ComboBox cboCliente
      Left = 6800
      Top = 530
      Width = 6000
      Height = 360
      Style = 2
      TabIndex = 1
   End
   Begin VB.Label lblTipo
      Left = 300
      Top = 1100
      Width = 1900
      Height = 300
      Caption = "Tipo de item"
   End
   Begin VB.ComboBox cboTipo
      Left = 300
      Top = 1430
      Width = 1900
      Height = 360
      Style = 2
      TabIndex = 2
   End
   Begin VB.Label lblBusca
      Left = 2500
      Top = 1100
      Width = 6300
      Height = 300
      Caption = "Nome ou código de barras"
   End
   Begin VB.TextBox txtBusca
      Left = 2500
      Top = 1430
      Width = 6300
      Height = 390
      Text = ""
      MaxLength = 150
      TabIndex = 3
   End
   Begin VB.CommandButton cmdPesquisar
      Left = 9200
      Top = 1430
      Width = 3000
      Height = 480
      Caption = "Pesquisar"
      TabIndex = 4
   End
   Begin VB.Label lblItem
      Left = 300
      Top = 2000
      Width = 8200
      Height = 300
      Caption = "Resultado da pesquisa"
   End
   Begin VB.ComboBox cboItem
      Left = 300
      Top = 2330
      Width = 8200
      Height = 360
      Style = 2
      TabIndex = 5
   End
   Begin VB.Label lblQuantidade
      Left = 9000
      Top = 2000
      Width = 1700
      Height = 300
      Caption = "Quantidade"
   End
   Begin VB.TextBox txtQuantidade
      Left = 9000
      Top = 2330
      Width = 1700
      Height = 390
      Text = ""
      MaxLength = 150
      TabIndex = 6
   End
   Begin VB.CommandButton cmdAdicionar
      Left = 11100
      Top = 2330
      Width = 1700
      Height = 480
      Caption = "Adicionar"
      TabIndex = 7
   End
   Begin VB.ListBox lstItens
      IntegralHeight = 0
      Left = 300
      Top = 3000
      Width = 12500
      Height = 2300

      TabIndex = 8
   End
   Begin VB.CommandButton cmdRemover
      Left = 300
      Top = 5400
      Width = 2400
      Height = 480
      Caption = "Remover item"
      TabIndex = 9
   End
   Begin VB.Label lblDesconto
      Left = 3200
      Top = 5350
      Width = 2400
      Height = 300
      Caption = "Desconto total (R$)"
   End
   Begin VB.TextBox txtDesconto
      Left = 3200
      Top = 5680
      Width = 2400
      Height = 390
      Text = ""
      MaxLength = 150
      TabIndex = 10
   End
   Begin VB.Label lblTotal
      Left = 6100
      Top = 5550
      Width = 6500
      Height = 600
      Caption = "Total: R$ 0,00"
   End
   Begin VB.Label lblForma
      Left = 300
      Top = 6300
      Width = 2300
      Height = 300
      Caption = "Pagamento"
   End
   Begin VB.ComboBox cboForma
      Left = 300
      Top = 6630
      Width = 2300
      Height = 360
      Style = 2
      TabIndex = 11
   End
   Begin VB.Label lblValor
      Left = 3000
      Top = 6300
      Width = 2300
      Height = 300
      Caption = "Valor do pagamento (R$)"
   End
   Begin VB.TextBox txtValor
      Left = 3000
      Top = 6630
      Width = 2300
      Height = 390
      Text = ""
      MaxLength = 150
      TabIndex = 12
   End
   Begin VB.Label lblRecebido
      Left = 5700
      Top = 6300
      Width = 2300
      Height = 300
      Caption = "Valor recebido (R$)"
   End
   Begin VB.TextBox txtRecebido
      Left = 5700
      Top = 6630
      Width = 2300
      Height = 390
      Text = ""
      MaxLength = 150
      TabIndex = 13
   End
   Begin VB.CommandButton cmdPagamento
      Left = 8500
      Top = 6630
      Width = 3000
      Height = 480
      Caption = "Adicionar pagamento"
      TabIndex = 14
   End
   Begin VB.ListBox lstPagamentos
      IntegralHeight = 0
      Left = 300
      Top = 7400
      Width = 8500
      Height = 1200

      TabIndex = 15
   End
   Begin VB.CommandButton cmdRemoverPagamento
      Left = 9200
      Top = 7500
      Width = 3400
      Height = 480
      Caption = "Remover pagamento"
      TabIndex = 16
   End
   Begin VB.CommandButton cmdFinalizar
      Left = 300
      Top = 8900
      Width = 2800
      Height = 480
      Caption = "Finalizar venda"
      TabIndex = 17
   End
   Begin VB.CommandButton cmdNova
      Left = 3600
      Top = 8900
      Width = 2800
      Height = 480
      Caption = "Nova venda"
      TabIndex = 18
   End
   Begin VB.CommandButton cmdFechar
      Left = 9900
      Top = 8900
      Width = 2800
      Height = 480
      Caption = "Fechar"
      TabIndex = 19
   End
End
Attribute VB_Name = "frmPDV"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mVisualPronto As Boolean

Private Type ItemCarrinho
    Tipo As String
    Codigo As Long
    Nome As String
    Quantidade As Long
    Preco As Currency
End Type

Private Type PagamentoCarrinho
    Forma As String
    Valor As Currency
    Recebido As Currency
End Type
Private mItens(1 To 200) As ItemCarrinho
Private mPagamentos(1 To 20) As PagamentoCarrinho
Private mQuantidadeItens As Long
Private mQuantidadePagamentos As Long
Private mResultadoPesquisa As ADODB.Recordset
Private Declare Function MoverArquivo Lib "kernel32" Alias "MoveFileExA" (ByVal origem As String, ByVal destino As String, ByVal opcoes As Long) As Long
Private mArquivoPendencia As String
Private mCanalBloqueio As Integer
Private mCaixaDisponivel As Boolean
Private mChaveVenda As String
Private mVendaEnviada As Boolean
Private mVendaConfirmada As Boolean

' Verifica a estrutura do banco e resolve pendências antes de liberar um novo carrinho.
Private Sub Form_Load()
    On Error GoTo Falha

    PrepararVisual Me
    mVisualPronto = True
    OrganizarVisual Me
    EstadoPDV
    mArquivoPendencia = PastaLocal() & "venda_" & CStr(UsuarioAtual) & ".pendente"
    mCanalBloqueio = FreeFile
    ' A trava fica aberta até o fechamento do PDV para impedir que duas instâncias
    ' no mesmo perfil do Windows tratem a pendência do mesmo operador.
    Open mArquivoPendencia & ".lock" For Binary Access Read Write Lock Read Write As #mCanalBloqueio
    Dim diagnostico As ADODB.Recordset

    Set diagnostico = Consultar("dbo.usp_Diagnostico")
    If CLng(diagnostico.Fields("VersaoBanco").Value) <> 7 Then
        Err.Raise vbObjectError + 330, , "Confira a versão do banco antes de vender."
    End If
    diagnostico.Close
    If Not ReconciliarVenda() Then
        Exit Sub
    End If
    PopularLista cboCaixa, Consultar("dbo.usp_CaixasListar"), "CaixaID", "Terminal"
    PopularLista cboCliente, Consultar("dbo.usp_ClientesListar"), "ClienteID", "Nome", True
    cboTipo.AddItem "Produto"
    cboTipo.AddItem "Serviço"
    cboTipo.ListIndex = 0
    cboForma.AddItem "DINHEIRO"
    cboForma.AddItem "PIX"
    cboForma.AddItem "DEBITO"
    cboForma.AddItem "CREDITO"
    cboForma.ListIndex = 0
    txtQuantidade.Text = "1"
    txtDesconto.Text = "0"
    mChaveVenda = NovoGUID()
    AtualizarResumo
    If cboCaixa.ListCount = 0 Then
        If MsgBox("Não há caixa aberto. Abrir o gerenciamento de caixa?", vbQuestion + vbYesNo, "SEV") = vbYes Then
            frmCaixa.Show vbModal, Me
            PopularLista cboCaixa, Consultar("dbo.usp_CaixasListar"), "CaixaID", "Terminal"
        End If
    End If
    mCaixaDisponivel = (cboCaixa.ListCount > 0)
    EstadoPDV
    If Not mCaixaDisponivel Then
        Controls("uiSubtitulo").Caption = "Abra um caixa e retorne ao PDV para vender."
    End If
    Exit Sub

Falha:
    ExibirErro Err.Description
End Sub

' Depois do envio, alterar o carrinho faria a mesma chave representar pedidos diferentes.
Private Sub ValidarEdicao()
    If Not mCaixaDisponivel Then
        Err.Raise vbObjectError + 331, , "Verifique o caixa e as pendências antes de vender."
    End If
    If mVendaEnviada Or mVendaConfirmada Then
        Err.Raise vbObjectError + 240, , "Venda já enviada. Consulte o resultado antes de prosseguir."
    End If
End Sub

' Produtos e serviços usam cadastros distintos. A seleção mantém o tipo junto ao código.
Private Sub cmdPesquisar_Click()
    On Error GoTo Falha

    If cboTipo.ListIndex = 0 Then
        Set mResultadoPesquisa = Consultar("dbo.usp_ProdutosListar", "@Busca", Trim$(txtBusca.Text))
        PopularLista cboItem, mResultadoPesquisa.Clone, "ProdutoID", "Nome"
    Else
        Set mResultadoPesquisa = Consultar("dbo.usp_ServicosListar", "@Busca", Trim$(txtBusca.Text))
        PopularLista cboItem, mResultadoPesquisa.Clone, "ServicoID", "Nome"
    End If
    Exit Sub

Falha:
    ExibirErro Err.Description
End Sub

Private Sub txtBusca_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        cmdPesquisar_Click
    End If
End Sub

Private Sub cboTipo_Click()
    cboItem.Clear
    Set mResultadoPesquisa = Nothing
    EstadoPDV
End Sub

' Localiza o item pelo identificador, pois a posição na lista pode mudar após uma pesquisa.
' O preço da tela serve para a prévia. O servidor consulta o preço vigente ao gravar.
Private Sub cmdAdicionar_Click()
    Dim chave As String, indiceItem As Long

    On Error GoTo Falha

    ValidarEdicao
    If mQuantidadeItens >= 200 Then
        Err.Raise vbObjectError + 241, , "Limite de 200 linhas por venda."
    End If
    If mResultadoPesquisa Is Nothing Then
        Err.Raise vbObjectError + 242, , "Pesquise e selecione um item."
    End If
    indiceItem = CodigoLista(cboItem)
    If cboTipo.ListIndex = 0 Then
        chave = "ProdutoID"
    Else
        chave = "ServicoID"
    End If
    mResultadoPesquisa.MoveFirst
    Do Until mResultadoPesquisa.EOF
        If CLng(mResultadoPesquisa.Fields(chave).Value) = indiceItem Then
            Exit Do
        End If
        mResultadoPesquisa.MoveNext
    Loop
    If mResultadoPesquisa.EOF Then
        Err.Raise vbObjectError + 243, , "Selecione um item válido."
    End If
    indiceItem = mQuantidadeItens + 1
    mItens(indiceItem).Quantidade = Inteiro(txtQuantidade.Text, 1)
    mItens(indiceItem).Codigo = CodigoLista(cboItem)
    mItens(indiceItem).Nome = Texto(mResultadoPesquisa.Fields("Nome").Value)
    mItens(indiceItem).Tipo = IIf(cboTipo.ListIndex = 0, "P", "S")
    If cboTipo.ListIndex = 0 Then
        mItens(indiceItem).Preco = CCur(mResultadoPesquisa.Fields("PrecoVenda").Value)
    Else
        mItens(indiceItem).Preco = CCur(mResultadoPesquisa.Fields("Preco").Value)
    End If
    If CDec(mItens(indiceItem).Quantidade) * mItens(indiceItem).Preco > CDec(9999999999.99@) Then
        Err.Raise vbObjectError + 244, , "Valor do item excede o limite."
    End If
    mQuantidadeItens = indiceItem
    AtualizarResumo
    Exit Sub

Falha:
    ExibirErro Err.Description
End Sub

' Acumula os valores em decimal e verifica o limite monetário antes da conversão para Currency.
Private Function Subtotal() As Currency
    Dim indiceItem As Long, valor As Variant

    valor = CDec(0)
    For indiceItem = 1 To mQuantidadeItens
        valor = valor + CDec(mItens(indiceItem).Quantidade) * mItens(indiceItem).Preco
    Next indiceItem
    If valor > CDec(9999999999.99@) Then
        Err.Raise vbObjectError + 244, , "Valor da venda excede o limite."
    End If
    Subtotal = CCur(valor)
End Function

' Descontos não podem tornar o total negativo. O limite do perfil é validado no servidor.
Private Function Total() As Currency
    Total = Subtotal() - Dinheiro(txtDesconto.Text)
    If Total < 0 Then
        Err.Raise vbObjectError + 245, , "Desconto maior que o subtotal."
    End If
End Function

' Recalcula o total aplicado e o troco a partir das parcelas, sem contar o dinheiro devolvido como receita.
Private Sub AtualizarResumo()
    Dim indiceItem As Long, totalPago As Currency, troco As Currency

    Controls("uiItensTitulo").Caption = IIf(mQuantidadeItens = 0, "Carrinho vazio. Pesquise um produto ou serviço.", Coluna("Tipo", 4) & Coluna("Descrição", 23) & Coluna("Qtd.", 5, True) & Coluna("Preço", 10, True) & Coluna("Subtotal", 11, True))
    lstItens.Clear
    For indiceItem = 1 To mQuantidadeItens
        lstItens.AddItem Coluna(mItens(indiceItem).Tipo, 4) & Coluna(mItens(indiceItem).Nome, 23) & Coluna(CStr(mItens(indiceItem).Quantidade), 5, True) & Coluna(Format$(mItens(indiceItem).Preco, "0.00"), 10, True) & Coluna(Format$(mItens(indiceItem).Quantidade * mItens(indiceItem).Preco, "0.00"), 11, True)
    Next indiceItem
    lstPagamentos.Clear
    For indiceItem = 1 To mQuantidadePagamentos
        lstPagamentos.AddItem mPagamentos(indiceItem).Forma & " | R$ " & Format$(mPagamentos(indiceItem).Valor, "0.00") & " | Troco: " & Format$(mPagamentos(indiceItem).Recebido - mPagamentos(indiceItem).Valor, "0.00")
        totalPago = totalPago + mPagamentos(indiceItem).Valor
        troco = troco + mPagamentos(indiceItem).Recebido - mPagamentos(indiceItem).Valor
    Next indiceItem
    lblTotal.Caption = "R$ " & Format$(Total(), "#,##0.00")
    Me.Controls("uiPago").Caption = "Pago   R$ " & Format$(totalPago, "#,##0.00")
    Me.Controls("uiFalta").Caption = "Falta   R$ " & Format$(Total() - totalPago, "#,##0.00")
    Me.Controls("uiTroco").Caption = "Troco   R$ " & Format$(troco, "#,##0.00")
    EstadoPDV
    AtualizarRolagem Me
End Sub

Private Sub txtDesconto_LostFocus()
    On Error GoTo Falha

    AtualizarResumo
    Exit Sub

Falha:
    ExibirErro Err.Description
End Sub

Private Sub cmdRemover_Click()
    Dim indiceItem As Long

    On Error GoTo Falha

    ValidarEdicao
    If lstItens.ListIndex < 0 Then
        Exit Sub
    End If
    For indiceItem = lstItens.ListIndex + 1 To mQuantidadeItens - 1
        mItens(indiceItem) = mItens(indiceItem + 1)
    Next indiceItem
    mQuantidadeItens = mQuantidadeItens - 1
    AtualizarResumo
    Exit Sub

Falha:
    ExibirErro Err.Description
End Sub

' Cada parcela separa o valor aplicado do recebido. Apenas dinheiro admite troco.
' O limite de vinte pagamentos acompanha a capacidade do vetor do carrinho.
Private Sub cmdPagamento_Click()
    Dim indiceItem As Long, valor As Currency, recebido As Currency

    On Error GoTo Falha

    ValidarEdicao
    If mQuantidadePagamentos >= 20 Then
        Err.Raise vbObjectError + 246, , "Limite de 20 pagamentos."
    End If
    valor = Dinheiro(txtValor.Text)
    If cboForma.Text = "DINHEIRO" Then
        recebido = Dinheiro(txtRecebido.Text)
    Else
        recebido = valor
    End If
    If valor <= 0 Or recebido < valor Then
        Err.Raise vbObjectError + 247, , "Valor positivo e recebido maior ou igual ao pagamento são obrigatórios."
    End If
    If cboForma.Text <> "DINHEIRO" And recebido <> valor Then
        Err.Raise vbObjectError + 248, , "Troco somente em dinheiro."
    End If
    indiceItem = mQuantidadePagamentos + 1
    mPagamentos(indiceItem).Forma = cboForma.Text
    mPagamentos(indiceItem).Valor = valor
    mPagamentos(indiceItem).Recebido = recebido
    mQuantidadePagamentos = indiceItem
    txtValor.Text = ""
    txtRecebido.Text = ""
    AtualizarResumo
    Exit Sub

Falha:
    ExibirErro Err.Description
End Sub

Private Sub cmdRemoverPagamento_Click()
    Dim indiceItem As Long

    On Error GoTo Falha

    ValidarEdicao
    If lstPagamentos.ListIndex < 0 Then
        Exit Sub
    End If
    For indiceItem = lstPagamentos.ListIndex + 1 To mQuantidadePagamentos - 1
        mPagamentos(indiceItem) = mPagamentos(indiceItem + 1)
    Next indiceItem
    mQuantidadePagamentos = mQuantidadePagamentos - 1
    AtualizarResumo
    Exit Sub

Falha:
    ExibirErro Err.Description
End Sub

' Usa ponto decimal no XML independentemente do separador regional do Windows.
Private Function DecimalXML(ByVal valor As Currency) As String
    DecimalXML = Replace(CStr(valor), ",", ".")
End Function

' O mesmo botão consulta uma tentativa incerta ou inicia uma venda. A consulta
' de uma tentativa enviada não deve disparar outra cobrança no mesmo clique.
Private Sub cmdFinalizar_Click()
    Dim itensXML As String, pagamentosXML As String, indiceItem As Long, totalPago As Currency
    Dim registros As ADODB.Recordset, cliente As Variant

    On Error GoTo Falha

    If Not mCaixaDisponivel Then
        Exit Sub
    End If
    If mVendaEnviada And Not mVendaConfirmada Then
        If Not ReconciliarVenda() Then
            Exit Sub
        End If
    End If
    If mVendaConfirmada Then
        Err.Raise vbObjectError + 249, , "Esta venda já foi concluída. Clique em Nova venda."
    End If
    If mQuantidadeItens = 0 Then
        Err.Raise vbObjectError + 250, , "Adicione itens à venda."
    End If
    For indiceItem = 1 To mQuantidadePagamentos
        totalPago = totalPago + mPagamentos(indiceItem).Valor
    Next indiceItem
    If totalPago <> Total() Then
        Err.Raise vbObjectError + 251, , "Os pagamentos não conferem com o total."
    End If
    cliente = IDOpcional(cboCliente)
    indiceItem = CodigoLista(cboCaixa)
    If MsgBox("Finalizar venda de R$ " & Format$(Total(), "0.00") & "?", vbYesNo + vbQuestion, "SEV") <> vbYes Then
        Exit Sub
    End If
    ' O servidor calcula os preços. Preserve a ordem e a representação dos dois XMLs,
    ' pois o resumo da operação também considera o conteúdo serializado.
    itensXML = "<itens>"
    For indiceItem = 1 To mQuantidadeItens
        itensXML = itensXML & "<item tipo='" & mItens(indiceItem).Tipo & "' id='" & CStr(mItens(indiceItem).Codigo) & "' qtd='" & CStr(mItens(indiceItem).Quantidade) & "'/>"
    Next indiceItem
    itensXML = itensXML & "</itens>"
    pagamentosXML = "<pagamentos>"
    For indiceItem = 1 To mQuantidadePagamentos
        pagamentosXML = pagamentosXML & "<pagamento forma='" & mPagamentos(indiceItem).Forma & "' valor='" & DecimalXML(mPagamentos(indiceItem).Valor) & "' recebido='" & DecimalXML(mPagamentos(indiceItem).Recebido) & "'/>"
    Next indiceItem
    pagamentosXML = pagamentosXML & "</pagamentos>"
    ' Uma queda após o envio pode ocultar uma venda já confirmada pelo banco.
    PersistirTentativa
    mVendaEnviada = True
    EstadoPDV
    txtDesconto.Enabled = False
    cboCaixa.Enabled = False
    cboCliente.Enabled = False
    cmdFinalizar.Enabled = False
    ' A mesma chave identifica itens e pagamentos até o SQL confirmar a transação completa.
    Set registros = Consultar("dbo.usp_FinalizarVenda", _
        "@CaixaID", CodigoLista(cboCaixa), _
        "@ClienteID", cliente, _
        "@Desconto", Dinheiro(txtDesconto.Text), _
        "@Chave", mChaveVenda, _
        "@Itens", itensXML, _
        "@Pagamentos", pagamentosXML)
    mVendaConfirmada = True
    EstadoPDV
    Kill mArquivoPendencia
    MsgBox "Venda " & Texto(registros.Fields("NumeroVenda").Value) & " concluída. Total R$ " & Format$(registros.Fields("TotalVenda").Value, "0.00"), vbInformation, "SEV - Confirmação"
    registros.Close
    cmdFinalizar.Enabled = False
    Exit Sub

Falha:
    Dim aviso As String

    aviso = Err.Description
    EstadoPDV
    If mVendaEnviada Then
        aviso = aviso & vbCrLf & "Use Consultar venda para verificar o resultado antes de prosseguir."
    End If
    If mVendaConfirmada Then
        aviso = "Venda confirmada. Confira o histórico e reabra o PDV para verificar a pendência local."
    End If
    ExibirErro aviso
End Sub

' Só descarta o carrinho depois de tratar a pendência. O novo pedido recebe outra chave.
Private Sub cmdNova_Click()
    On Error GoTo Falha

    If Not mCaixaDisponivel Then
        Exit Sub
    End If
    If Len(Dir$(mArquivoPendencia)) > 0 Then
        If Not ReconciliarVenda() Then
            Exit Sub
        End If
    End If
    If (mQuantidadeItens > 0 Or mQuantidadePagamentos > 0 Or Len(txtValor.Text) > 0 Or Len(txtRecebido.Text) > 0) And Not mVendaConfirmada Then
        If MsgBox("Descartar este carrinho? Se houve erro de conexão, confira o histórico antes de continuar.", vbYesNo + vbQuestion) <> vbYes Then
            Exit Sub
        End If
    End If
    mQuantidadeItens = 0
    mQuantidadePagamentos = 0
    mVendaEnviada = False
    mVendaConfirmada = False
    mChaveVenda = NovoGUID()
    txtDesconto.Enabled = True
    cboCaixa.Enabled = True
    cboCliente.Enabled = True
    txtDesconto.Text = "0"
    txtValor.Text = ""
    txtRecebido.Text = ""
    AtualizarResumo
    Exit Sub

Falha:
    ExibirErro Err.Description
End Sub

Private Sub cmdFechar_Click()
    Unload Me
End Sub

' Sair pode perder o carrinho local. A pendência de uma tentativa enviada deve sobreviver à janela.
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If mVendaEnviada And Not mVendaConfirmada Then
        If MsgBox("Tentativa pendente. Fechar e consultar o resultado no próximo acesso ao PDV?", vbYesNo + vbDefaultButton2, "SEV") <> vbYes Then
            Cancel = 1
        End If
        Exit Sub
    End If
    If (mQuantidadeItens > 0 Or mQuantidadePagamentos > 0 Or Len(txtValor.Text) > 0 Or Len(txtRecebido.Text) > 0) And Not mVendaConfirmada Then
        If MsgBox("Fechar sem concluir? Em caso de falha de conexão, consulte o histórico para confirmar se a venda foi gravada.", vbYesNo + vbQuestion) <> vbYes Then
            Cancel = 1
        End If
    End If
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
    If KeyCode = vbKeyF9 And cmdFinalizar.Enabled Then
        KeyCode = 0
        cmdFinalizar_Click
    End If
    If KeyCode = vbKeyF4 And cmdAdicionar.Enabled Then
        KeyCode = 0
        cmdAdicionar_Click
    End If
End Sub

Private Sub cboForma_Click()
    txtRecebido.Enabled = (cboForma.Text = "DINHEIRO")
    If Not txtRecebido.Enabled Then
        txtRecebido.Text = ""
    End If
    EstadoPDV
End Sub

Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    If mCanalBloqueio > 0 Then
        Close #mCanalBloqueio
    End If
End Sub

' Grava contexto e chave em arquivo temporário. A recuperação identifica a operação,
' mas não reconstrói os itens nem os pagamentos do carrinho.
Private Sub PersistirTentativa()
    Dim canal As Integer, temporario As String

    On Error GoTo Falha

    temporario = mArquivoPendencia & ".tmp"
    canal = FreeFile
    Open temporario For Output As #canal
    Print #canal, ContextoBanco()
    Print #canal, mChaveVenda
    Close #canal
    ' Publica antes da chamada ADO, sem sobrescrever uma pendência existente.
    If MoverArquivo(temporario, mArquivoPendencia, 8) <> 0 Then
        Exit Sub
    End If

Falha:
    On Error Resume Next
    If canal > 0 Then
        Close #canal
    End If
    On Error GoTo 0

    Err.Raise vbObjectError + 312, , "Não foi possível preservar a chave. Venda não enviada."
End Sub

' Confere a origem antes da consulta. Se o servidor encerrar a chave sem venda,
' a próxima tentativa precisa de uma chave nova para rejeitar envios atrasados.
Private Function ReconciliarVenda() As Boolean
    Dim canal As Integer, contexto As String, chave As String, registros As ADODB.Recordset
    Dim aviso As String

    On Error GoTo Falha

    If Len(Dir$(mArquivoPendencia)) = 0 Then
        If mVendaEnviada Then
            Err.Raise vbObjectError + 313
        End If
        ReconciliarVenda = True
        Exit Function
    End If
    canal = FreeFile
    Open mArquivoPendencia For Input As #canal
    Line Input #canal, contexto
    Line Input #canal, chave
    Close #canal
    canal = 0
    If contexto <> ContextoBanco() Or Len(chave) <> 36 Or chave Like "*[!0-9A-Fa-f-]*" Then
        Err.Raise vbObjectError + 314
    End If
    ' Após perda de conexão, consulte a chave gravada antes de permitir outra cobrança.
    Set registros = Consultar("dbo.usp_ReconciliarVenda", "@Chave", chave)
    aviso = Texto(registros.Fields("Situacao").Value)
    If aviso = "SEM REGISTRO" Then
        MsgBox "Tentativa anterior encerrada sem venda. Confira os itens antes de finalizar novamente.", vbInformation, "SEV"
    Else
        MsgBox "Venda " & Texto(registros.Fields("NumeroVenda").Value) & " - " & aviso & ". Não repita a venda.", vbInformation, "SEV"
        If mVendaEnviada Then
            mVendaConfirmada = True
        End If
    End If
    registros.Close
    Kill mArquivoPendencia
    If mVendaEnviada Then
        mVendaEnviada = False
        mChaveVenda = NovoGUID()
        txtDesconto.Enabled = True
        cboCaixa.Enabled = True
        cboCliente.Enabled = True
        EstadoPDV
        Exit Function
    End If
    ReconciliarVenda = True
    Exit Function

Falha:
    On Error Resume Next
    If canal > 0 Then
        Close #canal
    End If
    ExibirErro "Tentativa pendente. Confira a conexão, o banco e o operador. Reabra o PDV para consultar novamente."
End Function

' Alterna entre edição, consulta da pendência e venda concluída. Para uma nova
' finalização, a soma das parcelas deve coincidir com o total após o desconto.
Private Sub EstadoPDV()
    Dim editar As Boolean, totalPago As Currency, indiceItem As Long

    If Not mVisualPronto Then
        Exit Sub
    End If
    editar = mCaixaDisponivel And Not mVendaEnviada And Not mVendaConfirmada
    cmdNova.Enabled = mCaixaDisponivel
    cmdAdicionar.Enabled = editar And cboItem.ListIndex >= 0 And mQuantidadeItens < 200 And Len(txtQuantidade.Text) > 0
    cmdRemover.Enabled = editar And lstItens.ListIndex >= 0
    cmdRemoverPagamento.Enabled = editar And lstPagamentos.ListIndex >= 0
    cmdPagamento.Enabled = editar And mQuantidadeItens > 0 And mQuantidadePagamentos < 20 And _
        Len(Trim$(txtValor.Text)) > 0 And (cboForma.Text <> "DINHEIRO" Or Len(Trim$(txtRecebido.Text)) > 0)
    cmdFinalizar.Caption = IIf(mVendaEnviada And Not mVendaConfirmada, "&Consultar venda [F9]", "&Finalizar venda [F9]")
    cmdFinalizar.Enabled = mCaixaDisponivel And mVendaEnviada And Not mVendaConfirmada
    If Not editar Or mQuantidadeItens = 0 Or cboCaixa.ListIndex < 0 Then
        Exit Sub
    End If
    On Error GoTo Incompleto

    For indiceItem = 1 To mQuantidadePagamentos
        totalPago = totalPago + mPagamentos(indiceItem).Valor
    Next indiceItem
    cmdFinalizar.Enabled = (totalPago = Total())

Incompleto:
End Sub

Private Sub lstItens_Click()
    If lstItens.ListIndex >= 0 Then
        lstItens.ToolTipText = mItens(lstItens.ListIndex + 1).Nome
    End If
    EstadoPDV
End Sub

Private Sub lstPagamentos_Click()
    EstadoPDV
End Sub

Private Sub cboItem_Click()
    EstadoPDV
End Sub

Private Sub txtValor_Change()
    EstadoPDV
End Sub

Private Sub txtRecebido_Change()
    EstadoPDV
End Sub

Private Sub txtDesconto_Change()
    EstadoPDV
End Sub

Private Sub txtQuantidade_Change()
    EstadoPDV
End Sub
