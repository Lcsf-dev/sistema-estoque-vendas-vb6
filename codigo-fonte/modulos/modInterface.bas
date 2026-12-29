Attribute VB_Name = "modInterface"
Option Explicit

' Layout em unidades lógicas de 96 DPI. O VB6/Windows converte twips
' para a escala do sistema. Não usamos subclassificação nem OCX externo.
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal mensagem As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function EstiloJanela Lib "user32" Alias "GetWindowLongA" (ByVal janela As Long, ByVal indice As Long) As Long
Private Declare Function AplicarEstilo Lib "user32" Alias "SetWindowLongA" (ByVal janela As Long, ByVal indice As Long, ByVal estilo As Long) As Long
Private Declare Function EscreverSimbolo Lib "gdi32" Alias "TextOutW" (ByVal contexto As Long, ByVal x As Long, ByVal y As Long, ByVal textoUnicode As Long, ByVal tamanho As Long) As Long
Private mOrganizando As Boolean
Private mEscala As Single
Private Const FUNDO As Long = &HF9F5F1
Private Const TEXTO As Long = &H33251B
Private Const SUAVE As Long = &H624C38
Private Const AZUL As Long = &H4A2B14
Private Const DESTAQUE As Long = &HF6DFCB

Private Function Menor(ByVal a As Single, ByVal b As Single) As Single
    If a < b Then Menor = a Else Menor = b
End Function
Private Function Maior(ByVal a As Single, ByVal b As Single) As Single
    If a > b Then Maior = a Else Maior = b
End Function

Private Sub Posicionar(ByVal f As Form, ByVal nome As String, ByVal x As Single, ByVal y As Single, ByVal largura As Single, ByVal altura As Single)
    Dim c As Control
    Set c = f.Controls(nome)
    If Left$(nome, 7) = "uiTraco" Then
        c.Move x * 15 * mEscala, y * 15 * mEscala, largura * 15 * mEscala, altura * 15 * mEscala
        Exit Sub
    End If
    If Left$(nome, 3) = "cmd" And c.Tag = "icone" Then
        Dim glifo As Long
        Select Case nome
            Case "cmdSalvar": glifo = &HE74E
            Case "cmdNovo", "cmdLimpar": glifo = &HE710
            Case "cmdFechar": glifo = &HE72B
            Case "cmdBackup": glifo = &HE896
            Case "cmdCancelarVenda": glifo = &HE711
            Case "cmdEntrar": glifo = &HE72A
            Case Else: glifo = &HE73E
        End Select
        DesenharIcone f, "ui" & nome, x, y + (altura - 24) / 2, glifo, FUNDO, AZUL
        x = x + 30: largura = largura - 30
    End If
    If TypeOf c Is ComboBox Then
        c.Move x * 15 * mEscala, y * 15 * mEscala, Maior(20, largura) * 15 * mEscala
    Else
        c.Move x * 15 * mEscala, y * 15 * mEscala, Maior(20, largura) * 15 * mEscala, Maior(16, altura) * 15 * mEscala
    End If
End Sub

Private Sub Rotulo(ByVal f As Form, ByVal nome As String, ByVal textoRotulo As String, Optional ByVal tamanho As Single = 10.5, Optional ByVal negrito As Boolean = False, Optional ByVal cor As Long = TEXTO)
    Dim c As VB.Label
    Set c = f.Controls.Add("VB.Label", nome)
    c.Caption = textoRotulo
    c.BackStyle = 0
    c.ForeColor = cor
    c.Font.Name = IIf(negrito, "Segoe UI Semibold", "Segoe UI")
    c.Font.Size = tamanho
    c.Tag = CStr(tamanho)
    c.Font.Bold = negrito
    c.Visible = True
    c.ZOrder 0
End Sub

Private Sub Painel(ByVal f As Form, ByVal nome As String, ByVal cor As Long)
    Dim c As VB.Label
    Set c = f.Controls.Add("VB.Label", nome)
    c.Caption = ""
    c.BackStyle = 1
    c.BackColor = cor
    c.Visible = True
    c.ZOrder 1
    If Left$(nome, 7) = "uiTraco" Then c.ZOrder 0
End Sub

Public Sub PrepararVisual(ByVal f As Form)
    Dim c As Control, i As Long, titulos As Variant
    f.ScaleMode = vbTwips
    If Left$(f.Caption, 6) <> "SEV - " Then f.Caption = "SEV - " & f.Caption
    f.BackColor = FUNDO
    f.Font.Name = "Segoe UI": f.Font.Size = 10.5
    f.KeyPreview = True
    For Each c In f.Controls
        If TypeOf c Is Image Then GoTo ProximoControle
        c.Font.Name = "Segoe UI": c.Font.Size = 10.5
        If TypeOf c Is Label Then
            c.BackStyle = 0: c.ForeColor = SUAVE
            Select Case c.Name
                Case "lblNome", "lblUsuario", "lblNomeRazao", "lblQuantidade", "lblPrecoVenda", "lblPreco", "lblPerfil"
                    If InStr(c.Caption, "*") = 0 Then c.Caption = c.Caption & " *"
            End Select
        ElseIf TypeOf c Is CommandButton Then
            ' BS_FLAT mantém o botão nativo, foco, Tab e teclas de acesso.
            AplicarEstilo c.hwnd, -16, EstiloJanela(c.hwnd, -16) Or &H8000&
            If f.Name <> "frmPrincipal" Then
                Select Case c.Name
                    Case "cmdSalvar", "cmdNovo", "cmdLimpar", "cmdFechar", "cmdFinalizar", "cmdEntrar", "cmdBackup", "cmdGravar", "cmdAbrir", "cmdMovimentar", "cmdFecharCaixa", "cmdCancelarVenda"
                        c.Tag = "icone"
                End Select
            End If
            c.BackColor = RGB(225, 234, 244)
            c.Font.Name = "Segoe UI Semibold"
            Select Case c.Name
                Case "cmdSalvar", "cmdFinalizar", "cmdEntrar", "cmdGravar", "cmdAbrir", "cmdAdicionar", "cmdPagamento"
                    c.BackColor = DESTAQUE
                Case "cmdCancelarVenda", "cmdSituacao", "cmdRemover", "cmdRemoverPagamento"
                    c.BackColor = RGB(252, 230, 227)
            End Select
            Select Case c.Name
                Case "cmdSalvar": c.Caption = "&Salvar  [F2]"
                Case "cmdPesquisar": c.Caption = "&Pesquisar  [F3]"
                Case "cmdNovo", "cmdLimpar": c.Caption = "&Novo  [F4]"
                Case "cmdAdicionar": c.Caption = "&Adicionar  [F4]"
                Case "cmdFinalizar": c.Caption = "&Finalizar venda  [F9]"
                Case "cmdFechar": c.Caption = "&Fechar"
            End Select
        ElseIf TypeOf c Is CheckBox Then
            c.BackColor = vbWhite: c.ForeColor = TEXTO
        Else
            c.BackColor = vbWhite: c.ForeColor = TEXTO
            If TypeOf c Is ListBox Then
                ' Permite ler linhas extensas também nos relatórios nativos.
                c.Font.Name = "Consolas"
                SendMessage c.hwnd, &H194, 0, 0
            End If
        End If
ProximoControle:
    Next c
    Dim comIcones As New Collection, elemento As Variant
    For Each c In f.Controls
        If c.Tag = "icone" Then comIcones.Add c.Name
    Next c
    For Each elemento In comIcones
        CriarIcone f, "ui" & elemento
    Next elemento
    Rotulo f, "uiTitulo", Replace(f.Caption, "SEV - ", ""), 23, True
    Rotulo f, "uiSubtitulo", "SEV  /  Gestão de estoque e vendas", 10.5, False, SUAVE
    Select Case f.Name
        Case "frmPrincipal"
            Painel f, "uiLateral", AZUL
            Rotulo f, "uiOperacoes", "OPERAÇÕES", 10, True, vbWhite
            Painel f, "uiAtivo", RGB(23, 184, 214)
            f.Controls("uiAtivo").Visible = False
            For i = 0 To 11
                CriarIcone f, "uiIcone" & i
            Next i
            Rotulo f, "uiCadastros", "CADASTROS", 10, True, vbWhite
            Rotulo f, "uiAdmin", "ADMINISTRAÇÃO", 10, True, vbWhite
            Rotulo f, "uiDiagnostico", "", 14, False, AZUL
            f.Controls("uiDiagnostico").Visible = False
            Rotulo f, "uiRecentes", "Vendas recentes", 13, True
            Rotulo f, "uiAlertas", "Estoque no mínimo", 13, True
            Rotulo f, "uiVendas", "", 10
            Rotulo f, "uiMinimo", "", 10
            For i = 0 To 6
                Painel f, "uiBarra" & i, RGB(37, 99, 235)
                Rotulo f, "uiDia" & i, "", 9, False, SUAVE
            Next i
            f.Controls("uiTitulo").Caption = "Visão geral"
            f.Controls("uiSubtitulo").Caption = "Seu negócio, em um só lugar."
            Rotulo f, "uiEstabelecimento", "Meu estabelecimento", 16, True
            Rotulo f, "uiUsuario", NomeUsuarioAtual & "  /  " & PerfilAtual, 10.5
            Rotulo f, "uiHoje", Format$(Date, "dd/mm/yyyy"), 10.5
            Rotulo f, "uiAtalhos", "Operações do dia", 17, True
            Rotulo f, "uiOrientacao", "Escolha uma operação para começar. Use o menu lateral para acessar os cadastros.", 11
            titulos = Array("VENDAS HOJE", "TOTAL VENDIDO", "ESTOQUE NO MÍNIMO", "CAIXAS ABERTOS")
            For i = 0 To 3
                Painel f, "uiCartao" & i, vbWhite
                Painel f, "uiTraco" & i, RGB(23, 184, 214)
                Rotulo f, "uiLegenda" & i, CStr(titulos(i)), 9.5, True, SUAVE
                Rotulo f, "uiValor" & i, "--", 24, True
            Next i
            f.cmdPDV.Caption = "&Nova venda  [F9]": f.cmdPDV.BackColor = DESTAQUE
            f.cmdCaixa.Caption = "&Gerenciar caixa"
            f.cmdEstoque.Caption = "&Estoque"
            f.cmdConsultas.Caption = "&Relatórios"
            f.cmdAbrirServicos.Caption = "Serviços"
            f.cmdUsuarios.Caption = "Usuários"
            f.cmdConfiguracoes.Caption = "Configurações"
            f.cmdTestarConexao.Caption = "Diagnóstico"
            f.cmdAtualizarPainel.Caption = "Atualizar indicadores"
            For Each c In f.Controls
                If TypeOf c Is CommandButton Then
                    If c.Name <> "cmdPDV" Then c.BackColor = RGB(224, 235, 249)
                End If
            Next c
            f.Width = 1180 * 15: f.Height = 770 * 15
        Case "frmPDV"
            f.Controls("uiTitulo").Caption = "Frente de caixa"
            f.Controls("uiSubtitulo").Caption = "F3 Pesquisar  /  F4 Adicionar item  /  F9 Finalizar venda"
            Painel f, "uiPagamentoFundo", vbWhite
            Rotulo f, "uiPagamentoTitulo", "Pagamento", 17, True
            Rotulo f, "uiTotalLegenda", "TOTAL DA VENDA", 10, True
            Rotulo f, "uiPago", "Pago   R$ 0,00", 11
            Rotulo f, "uiFalta", "Falta   R$ 0,00", 11
            Rotulo f, "uiTroco", "Troco   R$ 0,00", 17, True, RGB(14, 116, 101)
            Rotulo f, "uiItensTitulo", "Tipo   /   Descrição                         Qtd.       Preço       Subtotal", 11, True
            f.lblTotal.Font.Size = 25: f.lblTotal.Font.Bold = True: f.lblTotal.ForeColor = AZUL
            f.cmdNova.Caption = "&Nova venda"
            f.Width = 1200 * 15: f.Height = 810 * 15
        Case "frmCategorias", "frmClientes", "frmFornecedores", "frmProdutos", "frmServicos"
            Painel f, "uiListaFundo", vbWhite
            Painel f, "uiEdicaoFundo", vbWhite
            Rotulo f, "uiColunas", "", 10, True, SUAVE
            Rotulo f, "uiEdicao", "Dados do cadastro", 14, True
            f.Controls("uiSubtitulo").Caption = "F3 Pesquisar  /  F2 Salvar  /  F4 Novo cadastro"
            f.Width = 1080 * 15: f.Height = 750 * 15
        Case "frmLogin"
            f.Controls("uiTitulo").Visible = False
            Rotulo f, "uiEstado", "SEV 1.3  |  Conectando...", 10, False, SUAVE
            f.Controls("uiEstado").Alignment = 2
            f.Controls("uiSubtitulo").Alignment = 2
            f.Controls("uiSubtitulo").Caption = "Controle hoje. Cresça amanhã."
            f.cmdEntrar.Default = True
            f.Width = 580 * 15: f.Height = 730 * 15
        Case Else
            Select Case f.Name
                Case "frmUsuarios"
                    titulos = Array("Usuários", "Dados e permissões", "Alteração de senha")
                    f.Controls("uiSubtitulo").Caption = "F2 Salvar   /   F4 Novo usuário   /   ESC Fechar"
                    Rotulo f, "uiPerfis", "", 10, False, SUAVE
                    Rotulo f, "uiCabUsuarios", "", 11, False, AZUL
                Case "frmCaixa"
                    titulos = Array("Abertura", "Caixa aberto", "Suprimento ou sangria", "Fechamento")
                    f.Controls("uiSubtitulo").Caption = "Confira o terminal e os valores antes de confirmar."
                    Rotulo f, "uiDiferenca", "", 11, True
                Case "frmConfiguracoes"
                    titulos = Array("Estabelecimento", "Regras comerciais", "Backup e recuperação")
                    f.Controls("uiSubtitulo").Caption = "Apenas administradores podem alterar estas configurações."
                    Rotulo f, "uiRestauracao", "Restaure com o SEV fechado, seguindo o guia de recuperação.", 10, False, SUAVE
                Case "frmEstoque"
                    titulos = Array("Selecionar produto", "Movimentação")
                    Rotulo f, "uiBusca", "Nome ou código de barras"
                    f.lblProduto.Caption = "Produto *"
                Case "frmConsultas"
                    titulos = Array("Consulta por período", "Detalhes da venda", "Cancelamento e estorno")
                    f.Controls("uiSubtitulo").Caption = "Vendas   /   Estoque   /   Caixa   /   Relatórios   /   Auditoria"
                    Rotulo f, "uiLinhas", "Escolha uma consulta e pressione F3.", 10, False, SUAVE
            End Select
            For i = 0 To UBound(titulos)
                Painel f, "uiFundo" & i, vbWhite
                Rotulo f, "uiSecao" & i, CStr(titulos(i)), 14, True, AZUL
            Next i
            f.Width = 1120 * 15
            f.Height = 770 * 15
    End Select
    ' Cabe na área útil aproximada; a barra de tarefas permanece acessível.
    f.Width = Menor(f.Width, Screen.Width - 300)
    f.Height = Menor(f.Height, Screen.Height - 1100)
    f.Move (Screen.Width - f.Width) / 2, Maior(0, (Screen.Height - f.Height - 600) / 2)
End Sub

Public Sub OrganizarVisual(ByVal f As Form)
    Dim w As Single, h As Single, minimoW As Single, minimoH As Single
    Dim c As Control, fonte As Single
    If mOrganizando Or f.WindowState = vbMinimized Then Exit Sub
    mOrganizando = True
    On Error GoTo Falha
    minimoW = 940: minimoH = 640
    If f.Name = "frmUsuarios" Or f.Name = "frmConsultas" Or f.Name = "frmCaixa" Then minimoW = 1080: minimoH = 710
    If f.Name = "frmPDV" Then minimoW = 1120: minimoH = 800
    Select Case f.Name
        Case "frmProdutos", "frmCategorias", "frmClientes", "frmFornecedores", "frmServicos": minimoH = 740
    End Select
    If f.Name = "frmPrincipal" Then minimoW = 1040: minimoH = 660
    If f.Name = "frmLogin" Then minimoW = 550: minimoH = 545
    If f.Name = "frmLogin" Then
        If f.Controls("txtNome").Visible Then minimoH = 700
    End If
    If f.WindowState = vbNormal Then
        If f.Width < Menor(minimoW * 15, Screen.Width - 300) Then f.Width = Menor(minimoW * 15, Screen.Width - 300)
        If f.Height < Menor(minimoH * 15, Screen.Height - 1100) Then f.Height = Menor(minimoH * 15, Screen.Height - 1100)
    End If
    w = f.ScaleWidth / 15: h = f.ScaleHeight / 15
    mEscala = 1
    Select Case f.Name
        Case "frmPrincipal": mEscala = Menor(1.35, Maior(1, Menor(w / 1164, h / 731)))
        Case "frmPDV": mEscala = Menor(1.2, Maior(1, Menor(w / 1184, h / 771)))
        Case "frmLogin": mEscala = 1
        Case Else: mEscala = Menor(1.25, Maior(1, Menor(w / 1080, h / 711)))
    End Select
    ' Quando a área útil é menor, reduza a grade inteira para preservar o rodapé.
    If f.Name = "frmPrincipal" Then minimoH = 690
    If f.Name = "frmLogin" Then minimoH = IIf(f.Controls("txtNome").Visible, 650, 505)
    mEscala = Menor(mEscala, Menor(w / minimoW, h / minimoH))
    If mEscala <= 0 Then GoTo Saida
    w = w / mEscala: h = h / mEscala
    fonte = Menor(12, Maior(11, 11 + (w - 1080) / 800))
    For Each c In f.Controls
        If Left$(c.Name, 2) = "ui" Then
            If TypeOf c Is Label And c.Name <> "uiAtivo" And Left$(c.Name, 7) <> "uiBarra" Then
                If IsNumeric(c.Tag) Then c.Font.Size = CSng(c.Tag) * mEscala
            End If
        ElseIf c.Name <> "lblTotal" Then
            c.Font.Size = fonte * mEscala
            If TypeOf c Is ListBox Then SendMessage c.hwnd, &H1A0, 0, CLng(26 * mEscala * 15 / Screen.TwipsPerPixelY)
            If f.Name = "frmPrincipal" And c.Left < 240 * 15 * mEscala Then c.Font.Size = 10.5 * mEscala
        End If
    Next c
    f.Controls("uiTitulo").Font.Size = 23 * mEscala
    f.Controls("uiSubtitulo").Font.Size = 11 * mEscala
    If f.Name <> "frmLogin" Then f.Controls("uiTitulo").Font.Name = "Segoe UI Semibold"
    Posicionar f, "uiTitulo", 28, 18, w - 56, 38
    Posicionar f, "uiSubtitulo", 30, 60, w - 60, 24
    Select Case f.Name
        Case "frmPrincipal": OrganizarPrincipal f, w, h
        Case "frmPDV": OrganizarPDV f, w, h
        Case "frmCategorias", "frmClientes", "frmFornecedores", "frmProdutos", "frmServicos": OrganizarCadastro f, w, h
        Case "frmLogin": OrganizarLogin f, w, h
        Case "frmUsuarios": OrganizarUsuarios f, w, h
        Case "frmCaixa": OrganizarCaixa f, w, h
        Case "frmEstoque": OrganizarEstoque f, w, h
        Case "frmConfiguracoes": OrganizarConfiguracoes f, w, h
        Case "frmConsultas": OrganizarConsultas f, w, h
    End Select
    AtualizarRolagem f
Saida:
    mOrganizando = False
    Exit Sub
Falha:
    ' Erros de layout não escondem falhas nas operações financeiras.
    RegistrarFalha "modInterface.OrganizarVisual", f.Name, Err.Number, Timer, "layout", Nothing
    Debug.Print "Layout " & f.Name & ": " & Err.Description
    Resume Saida
End Sub

Public Sub AtualizarRolagem(ByVal f As Form)
    Dim c As Control, i As Long, extensao As Single, fonteAnterior As StdFont
    Set fonteAnterior = f.Font
    For Each c In f.Controls
        If TypeOf c Is ListBox Then
            Set f.Font = c.Font
            extensao = 0
            For i = 0 To c.ListCount - 1
                extensao = Maior(extensao, f.TextWidth(c.List(i)) / Screen.TwipsPerPixelX + 28)
            Next i
            SendMessage c.hwnd, &H194, CLng(extensao), 0
        End If
    Next c
    Set f.Font = fonteAnterior
End Sub

Private Sub OrganizarPrincipal(ByVal f As Form, ByVal w As Single, ByVal h As Single)
    Dim x As Single, largura As Single, cartao As Single, i As Long, nomes As Variant, y As Single
    x = 264: largura = w - x - 30: cartao = (largura - 42) / 4
    f.Controls("uiEstabelecimento").Font.Size = 16 * mEscala
    f.Controls("uiUsuario").Font.Size = 10.5 * mEscala
    f.Controls("uiAtalhos").Font.Size = 17 * mEscala
    f.Controls("uiOrientacao").Font.Size = 11 * mEscala
    Posicionar f, "uiLateral", 0, 0, 232, h
    Dim icones As Variant, botao As CommandButton, linha As Single
    Posicionar f, "uiLogo", 8, 9, 218, 57
    Posicionar f, "uiOperacoes", 18, 74, 194, 22
    Posicionar f, "uiCadastros", 18, 266, 194, 22
    Posicionar f, "uiAdmin", 18, 497, 194, 22
    Posicionar f, "cmdLogs", 12, 644, 208, 33
    nomes = Array("cmdProdutos", "cmdCategorias", "cmdClientes", "cmdFornecedores", "cmdAbrirServicos", "cmdUsuarios", "cmdConfiguracoes", "cmdTestarConexao")
    icones = Array(&HE7BF, &HE8C7, &HE7B8, &HE9D2, &HE719, &HE8FD, &HE716, &HE7C1, &HE90F, &HE77B, &HE713, &HE9D9)
    For i = 0 To 11
        linha = 99 + i * 40 + IIf(i >= 4, 32, 0) + IIf(i >= 9, 32, 0)
        If i <= 3 Then
            Set botao = f.cmdOperacao(i)
        Else
            Set botao = f.Controls(nomes(i - 4))
        End If
        botao.Move 46 * 15 * mEscala, linha * 15 * mEscala, 170 * 15 * mEscala, 34 * 15 * mEscala
        botao.Font.Size = 11 * mEscala
        botao.TabIndex = i + 4
        DesenharIcone f, "uiIcone" & i, 14, linha + 5, CLng(icones(i)), AZUL, IIf(botao.Enabled, RGB(114, 218, 238), RGB(149, 163, 180))
    Next i
    If f.Controls("uiAtivo").Visible Then DestacarMenu f, CInt(f.Controls("uiAtivo").Tag)
    Posicionar f, "uiTitulo", x, 18, largura - 130, 44
    Posicionar f, "uiSubtitulo", x, 64, largura, 24
    Posicionar f, "uiHoje", w - 146, 32, 120, 24
    Posicionar f, "uiEstabelecimento", x, 94, largura * 0.6, 34
    Posicionar f, "uiUsuario", x + largura * 0.61, 101, largura * 0.39, 24
    For i = 0 To 3
        Posicionar f, "uiCartao" & i, x + i * (cartao + 14), 143, cartao, 104
        Posicionar f, "uiTraco" & i, x + i * (cartao + 14), 143, cartao, 4
        Posicionar f, "uiLegenda" & i, x + i * (cartao + 14) + 10, 155, cartao - 16, 36
        Posicionar f, "uiValor" & i, x + i * (cartao + 14) + 10, 192, cartao - 14, 46
        f.Controls("uiValor" & i).Font.Size = Menor(24, Maior(15, cartao / 11)) * mEscala
        f.Controls("uiLegenda" & i).Font.Size = 9.5 * mEscala
    Next i
    y = h - 163
    Posicionar f, "uiAtalhos", x, y, largura, 34
    nomes = Array("cmdPDV", "cmdCaixa", "cmdEstoque", "cmdConsultas")
    For i = 0 To 3
        Posicionar f, CStr(nomes(i)), x + i * (cartao + 14), y + 41, cartao, 50
    Next i
    f.Controls("uiOrientacao").Caption = "Vendas em R$  /  últimos 7 dias"
    Posicionar f, "uiDiagnostico", x, 270, largura, y - 272
    Posicionar f, "uiOrientacao", x, 268, largura * 0.36, 42
    Posicionar f, "uiRecentes", x + largura * 0.37, 268, largura * 0.3, 36
    Posicionar f, "uiAlertas", x + largura * 0.68, 268, largura * 0.32, 36
    Posicionar f, "uiVendas", x + largura * 0.37, 311, largura * 0.29, y - 318
    Posicionar f, "uiMinimo", x + largura * 0.68, 311, largura * 0.32, y - 318
    For i = 0 To 6
        Posicionar f, "uiDia" & i, x, 312 + i * (y - 322) / 7, 140, 22
        Posicionar f, "uiBarra" & i, x + 140, 314 + i * (y - 322) / 7, 22, 16
        f.Controls("uiBarra" & i).Width = Maior(15, Val(f.Controls("uiBarra" & i).Tag) * (largura * 0.35 - 142) * 15 * mEscala)
    Next i
    f.cmdPDV.TabIndex = 0: f.cmdCaixa.TabIndex = 1: f.cmdEstoque.TabIndex = 2: f.cmdConsultas.TabIndex = 3
    Posicionar f, "lblPainel", x, h - 47, largura - 230, 32
    Posicionar f, "cmdAtualizarPainel", w - 238, h - 52, 208, 34
End Sub

Private Sub OrganizarCadastro(ByVal f As Form, ByVal w As Single, ByVal h As Single)
    Dim lista As Single, x As Single, largura As Single, nomes As Variant, rotulos As Variant
    Dim i As Long, y As Single, coluna As Single, campo As Single, botoes As Variant
    lista = w * 0.42: x = lista + 56: largura = w - x - 42
    f.Controls("uiEdicao").Font.Size = 14 * mEscala
    Posicionar f, "uiListaFundo", 20, 103, lista + 10, h - 182
    Posicionar f, "uiEdicaoFundo", x - 16, 103, largura + 32, h - 182
    Posicionar f, "uiEdicao", x, 119, largura, 30
    If f.Name = "frmServicos" Then
        Posicionar f, "lblBusca", 34, 120, lista - 24, 25
        f.lblBusca.Caption = "Pesquisar serviços"
        Posicionar f, "lblTitulo", x, 158, largura, 26
        nomes = Array("Nome", "Descricao", "Preco", "Duracao")
        Posicionar f, "lblOrientacao", x, h - 177, largura, 42
        Posicionar f, "lblStatus", x, h - 130, largura, 36
    Else
        Posicionar f, "lblPesquisa", 34, 120, lista - 24, 25
        f.lblPesquisa.Caption = "Pesquisar registros"
        Posicionar f, "lblRegistro", x, 158, largura, 26
        Select Case f.Name
            Case "frmCategorias": nomes = Array("Nome")
            Case "frmClientes": nomes = Array("Nome", "CPF_CNPJ", "Telefone", "Email", "Endereco")
            Case "frmFornecedores": nomes = Array("NomeRazao", "CNPJ", "Telefone", "Email")
            Case "frmProdutos": nomes = Array("Nome", "CodigoBarras", "CategoriaID", "FornecedorID", "PrecoCusto", "PrecoVenda", "EstoqueMinimo")
        End Select
    End If
    Posicionar f, "txtBusca", 34, 157, lista - 28, 31
    Posicionar f, "cmdPesquisar", 34, 199, lista - 28, 34
    Posicionar f, "chkInativos", 34, 244, lista - 28, 27
    Cabecalho f, "uiColunas", "lstRegistros"
    Posicionar f, "uiColunas", 36, 278, lista - 28, 24
    Posicionar f, "lstRegistros", 34, 306, lista - 28, h - 402
    f.txtBusca.TabIndex = 0: f.cmdPesquisar.TabIndex = 1: f.chkInativos.TabIndex = 2: f.lstRegistros.TabIndex = 3
    For i = 0 To UBound(nomes)
        y = 207 + (i \ 2) * 87
        coluna = x + (i Mod 2) * (largura + 20) / 2
        campo = (largura - 20) / 2
        If i = 0 Then
            y = 207: coluna = x: campo = largura
        Else
            y = 294 + ((i - 1) \ 2) * 87
            coluna = x + ((i - 1) Mod 2) * (largura + 20) / 2
        End If
        If f.Name = "frmServicos" Then
            If i = 1 Then y = 294: coluna = x: campo = largura
            If i >= 2 Then y = 436: coluna = x + (i - 2) * (largura + 20) / 2
        End If
        Posicionar f, "lbl" & nomes(i), coluna, y, campo, 24
        Posicionar f, "txt" & nomes(i), coluna, y + 29, campo, 33
        f.Controls("txt" & nomes(i)).TabIndex = 4 + i
    Next i
    If f.Name = "frmServicos" Then
        Posicionar f, "txtDescricao", x, 323, largura, 89
        f.lblDuracao.Caption = "Duração (minutos)"
    End If
    If f.Name = "frmProdutos" Then Posicionar f, "lblSaldo", x, h - 151, largura, 52
    botoes = Array("cmdSalvar", "cmdNovo", "cmdSituacao", "cmdFechar")
    If f.Name = "frmServicos" Then botoes(1) = "cmdLimpar"
    For i = 0 To 3
        Posicionar f, CStr(botoes(i)), 24 + i * (w - 36) / 4, h - 60, (w - 84) / 4, 38
        f.Controls(botoes(i)).TabIndex = 20 + i
    Next i
End Sub

Private Sub OrganizarPDV(ByVal f As Form, ByVal w As Single, ByVal h As Single)
    Dim direita As Single, x As Single, esquerda As Single, largura As Single, rodape As Single
    direita = Maior(330, Menor(440, w * 0.3)): x = w - direita - 24
    f.lblTotal.Font.Size = 25 * mEscala
    f.Controls("uiTroco").Font.Size = 17 * mEscala
    f.Controls("uiPago").Font.Size = 11 * mEscala
    f.Controls("uiFalta").Font.Size = 11 * mEscala
    f.Controls("uiPagamentoTitulo").Font.Size = 17 * mEscala
    Cabecalho f, "uiItensTitulo", "lstItens"
    esquerda = x - 48: largura = direita - 32: rodape = h - 74
    Posicionar f, "uiPagamentoFundo", x, 100, direita, h - 120
    Posicionar f, "uiPagamentoTitulo", x + 16, 116, largura, 29
    Posicionar f, "uiTotalLegenda", x + 16, 157, largura, 24
    Posicionar f, "lblTotal", x + 16, 185, largura, 48
    Posicionar f, "uiPago", x + 16, 240, largura, 23
    Posicionar f, "uiFalta", x + 16, 269, largura, 23
    Posicionar f, "uiTroco", x + 16, 303, largura, 35
    Posicionar f, "lblForma", x + 16, 352, largura, 22
    Posicionar f, "cboForma", x + 16, 378, largura, 32
    Posicionar f, "lblValor", x + 16, 421, (largura - 14) / 2, 38
    Posicionar f, "lblRecebido", x + 23 + largura / 2, 421, (largura - 14) / 2, 38
    f.lblValor.Caption = "Valor do pagamento (R$)": f.lblRecebido.Caption = "Recebido (R$)"
    Posicionar f, "txtValor", x + 16, 462, (largura - 14) / 2, 32
    Posicionar f, "txtRecebido", x + 23 + largura / 2, 462, (largura - 14) / 2, 32
    Posicionar f, "cmdPagamento", x + 16, 507, largura, 35
    Posicionar f, "lstPagamentos", x + 16, 553, largura, Maior(40, h - 716)
    Posicionar f, "cmdRemoverPagamento", x + 16, h - 148, largura, 29
    Posicionar f, "cmdFinalizar", x + 16, h - 102, largura, 54
    Posicionar f, "lblCaixa", 24, 111, (esquerda - 16) / 2, 24
    Posicionar f, "cboCaixa", 24, 141, (esquerda - 16) / 2, 32
    Posicionar f, "lblCliente", 32 + esquerda / 2, 111, (esquerda - 16) / 2, 24
    Posicionar f, "cboCliente", 32 + esquerda / 2, 141, (esquerda - 16) / 2, 32
    Posicionar f, "lblTipo", 24, 193, 128, 23
    Posicionar f, "cboTipo", 24, 223, 128, 32
    Posicionar f, "lblBusca", 168, 193, esquerda - 144, 23
    Posicionar f, "txtBusca", 168, 223, esquerda - 310, 33
    Posicionar f, "cmdPesquisar", esquerda - 124, 221, 148, 36
    Posicionar f, "lblItem", 24, 276, esquerda - 278, 23
    Posicionar f, "cboItem", 24, 306, esquerda - 278, 33
    Posicionar f, "lblQuantidade", esquerda - 236, 276, 105, 23
    Posicionar f, "txtQuantidade", esquerda - 236, 306, 105, 33
    Posicionar f, "cmdAdicionar", esquerda - 114, 304, 138, 37
    Posicionar f, "uiItensTitulo", 24, 362, esquerda, 27
    Posicionar f, "lstItens", 24, 400, esquerda, Maior(120, h - 571)
    Posicionar f, "cmdRemover", 24, h - 150, 168, 35
    Posicionar f, "lblDesconto", esquerda - 200, h - 155, 224, 22
    Posicionar f, "txtDesconto", esquerda - 200, h - 129, 224, 33
    Posicionar f, "cmdNova", 24, rodape, 200, 43
    Posicionar f, "cmdFechar", esquerda - 144, rodape, 168, 43
End Sub

Private Sub OrganizarLogin(ByVal f As Form, ByVal w As Single, ByVal h As Single)
    Dim x As Single, largura As Single, y As Single
    largura = Menor(450, w - 80): x = (w - largura) / 2
    Posicionar f, "uiLogo", (w - 342) / 2, 12, 342, 90
    Posicionar f, "uiSubtitulo", x, 105, largura, 26
    Posicionar f, "uiEstado", x, h - 36, largura, 24
    y = 142
    If f.txtNome.Visible Then
        Posicionar f, "lblNome", x, y, largura, 24
        Posicionar f, "txtNome", x, y + 29, largura, 34
        y = y + 72
    End If
    Posicionar f, "lblUsuario", x, y, largura, 24
    Posicionar f, "txtUsuario", x, y + 29, largura, 36
    y = y + 72
    Posicionar f, "lblSenha", x, y, largura, 24
    Posicionar f, "txtSenha", x, y + 29, largura, 36
    y = y + 72
    If f.txtConfirmacao.Visible Then
        Posicionar f, "lblConfirmacao", x, y, largura, 24
        Posicionar f, "txtConfirmacao", x, y + 29, largura, 34
        y = y + 72
    End If
    Posicionar f, "chkMostrar", x, y, largura, 26
    Posicionar f, "cmdEntrar", x, y + 34, largura, 46
    Posicionar f, "lblAviso", x, y + 87, largura, 52
End Sub

Private Sub Secao(ByVal f As Form, ByVal indice As Long, ByVal x As Single, ByVal y As Single, ByVal largura As Single, ByVal altura As Single)
    Posicionar f, "uiFundo" & indice, x, y, largura, altura
    Posicionar f, "uiSecao" & indice, x + 18, y + 10, largura - 36, 30
    f.Controls("uiSecao" & indice).Font.Size = 14 * mEscala
End Sub

Private Sub Campo(ByVal f As Form, ByVal nome As String, ByVal x As Single, ByVal y As Single, ByVal largura As Single, Optional ByVal prefixo As String = "txt")
    Posicionar f, "lbl" & nome, x, y, largura, 24
    Posicionar f, prefixo & nome, x, y + 26, largura, 32
End Sub

Private Sub OrganizarUsuarios(ByVal f As Form, ByVal w As Single, ByVal h As Single)
    Dim x As Single, largura As Single, metade As Single
    x = w * 0.52
    largura = w - x - 56: metade = (largura - 16) / 2
    Secao f, 0, 20, 96, x - 36, h - 116
    Posicionar f, "uiCabUsuarios", 38, 149, x - 70, 25
    Posicionar f, "lstUsuarios", 38, 177, x - 72, h - 218
    Cabecalho f, "uiCabUsuarios", "lstUsuarios"
    Secao f, 1, x, 96, largura + 36, 305
    Secao f, 2, x, 416, largura + 36, h - 506
    x = x + 18
    Campo f, "Nome", x, 147, largura
    Campo f, "Usuario", x, 218, metade
    Campo f, "Perfil", x + metade + 16, 218, metade, "cbo"
    Posicionar f, "chkAtivo", x, 286, largura, 28
    Posicionar f, "uiPerfis", x, 322, largura, 66
    Campo f, "Senha", x, 461, largura
    Campo f, "Confirmacao", x, 534, largura
    Posicionar f, "cmdSalvar", x, h - 68, metade, 40
    Posicionar f, "cmdNovo", x + metade + 16, h - 68, metade, 40
End Sub

Private Sub OrganizarCaixa(ByVal f As Form, ByVal w As Single, ByVal h As Single)
    Dim lado As Single, x As Single, largura As Single, meio As Single
    lado = (w - 56) / 2: x = lado + 54: largura = lado - 36: meio = (largura - 16) / 2
    Secao f, 0, 20, 96, lado, 230
    Secao f, 1, x - 18, 96, lado, 230
    Secao f, 2, 20, 342, lado, h - 362
    Secao f, 3, x - 18, 342, lado, h - 362
    Campo f, "Terminal", 38, 149, meio, "cbo"
    Campo f, "Inicial", 54 + meio, 149, meio
    Posicionar f, "cmdAbrir", 38, 249, largura, 42
    Campo f, "Caixa", x, 149, largura - 188, "cbo"
    Posicionar f, "cmdAtualizar", x + largura - 176, 173, 176, 36
    Posicionar f, "lblResumo", x, 224, largura, 90
    Campo f, "Tipo", 38, 399, meio, "cbo"
    Campo f, "Valor", 54 + meio, 399, meio
    Campo f, "Motivo", 38, 480, largura
    Campo f, "Conferido", x, 399, largura
    Posicionar f, "uiDiferenca", x, 490, largura, 60
    Posicionar f, "cmdMovimentar", 38, h - 90, largura, 42
    Posicionar f, "cmdFecharCaixa", x, h - 90, largura, 42
End Sub

Private Sub OrganizarEstoque(ByVal f As Form, ByVal w As Single, ByVal h As Single)
    Dim metade As Single, x As Single
    metade = (w - 96) / 2: x = 58 + metade
    Secao f, 0, 20, 96, w - 40, 153
    Secao f, 1, 20, 265, w - 40, h - 355
    Posicionar f, "uiBusca", 38, 148, metade, 24
    Posicionar f, "txtBusca", 38, 174, metade - 164, 32
    Posicionar f, "cmdPesquisar", 48 + metade - 164, 172, 154, 36
    Campo f, "Produto", x, 148, metade, "cbo"
    Campo f, "Tipo", 38, 319, metade, "cbo"
    Campo f, "Quantidade", x, 319, metade
    Campo f, "Motivo", 38, 405, w - 76
    Posicionar f, "txtMotivo", 38, 431, w - 76, h - 545
    Posicionar f, "cmdGravar", w - 440, h - 69, 220, 42
    Posicionar f, "cmdFechar", w - 205, h - 69, 185, 42
End Sub

Private Sub OrganizarConfiguracoes(ByVal f As Form, ByVal w As Single, ByVal h As Single)
    Dim x As Single, largura As Single, i As Long, nomes As Variant
    x = w * 0.56: largura = x - 72
    Secao f, 0, 20, 96, x - 36, 135
    Campo f, "Nome", 38, 144, largura
    Secao f, 1, 20, 247, x - 36, h - 336
    Posicionar f, "chkNegativo", 38, 295, largura, 30
    nomes = Array("Administrador", "Gerente", "Vendedor")
    For i = 0 To 2
        Posicionar f, "lbl" & nomes(i), 38, 353 + 57 * i, largura - 112, 42
        Posicionar f, "txt" & nomes(i), x - 134, 348 + 57 * i, 100, 32
    Next i
    Posicionar f, "cmdSalvar", 20, h - 69, x - 36, 42
    Secao f, 2, x, 96, w - x - 20, h - 116
    Posicionar f, "lblBackup", x + 18, 157, w - x - 56, h - 369
    Posicionar f, "uiRestauracao", x + 18, h - 187, w - x - 56, 72
    Posicionar f, "cmdBackup", x + 18, h - 90, w - x - 56, 42
End Sub

Private Sub OrganizarConsultas(ByVal f As Form, ByVal w As Single, ByVal h As Single)
    Dim x As Single, y As Single, largura As Single
    x = w * 0.48: y = h - 254: largura = w - x - 56
    Secao f, 0, 20, 96, w - 40, y - 112
    Posicionar f, "uiLinhas", 285, 112, w - 570, 25
    Posicionar f, "cmdAnterior", w - 274, 104, 112, 33
    Posicionar f, "cmdProxima", w - 150, 104, 112, 33
    Campo f, "Tipo", 38, 146, w - 770, "cbo"
    Campo f, "Inicio", w - 716, 146, 158
    Campo f, "Fim", w - 544, 146, 158
    Posicionar f, "cmdPesquisar", w - 372, 170, 158, 36
    Posicionar f, "cmdExportar", w - 200, 170, 162, 36
    Posicionar f, "lstResultado", 38, 222, w - 76, y - 256
    Secao f, 1, 20, y, x - 36, 234
    Campo f, "Venda", 38, y + 44, 167
    Posicionar f, "cmdItens", 219, y + 68, x - 253, 36
    Posicionar f, "txtDetalhes", 38, y + 118, x - 72, 98
    Secao f, 2, x, y, w - x - 20, 234
    Campo f, "Caixa", x + 18, y + 44, largura, "cbo"
    Campo f, "Motivo", x + 18, y + 110, largura
    Posicionar f, "cmdCancelarVenda", x + 18, y + 181, largura, 36
End Sub

Private Sub Cabecalho(ByVal f As Form, ByVal nome As String, ByVal lista As String)
    Set f.Controls(nome).Font = f.Controls(lista).Font
    f.Controls(nome).ForeColor = AZUL
End Sub

Public Function EstadoEdicao(ByVal f As Form) As String
    Dim c As Control, valor As String
    For Each c In f.Controls
        valor = ""
        Select Case c.Name
            Case "txtBusca", "chkInativos", "chkMostrar", "txtDetalhes", "txtInicio", "txtFim", "txtVenda"
                ' Filtros não alteram o cadastro.
            Case "txtSenha", "txtConfirmacao"
                valor = CStr(Len(c.Text))
            Case Else
                If TypeOf c Is TextBox Then valor = c.Text
                If TypeOf c Is CheckBox Then valor = CStr(c.Value)
                If TypeOf c Is ComboBox And (f.Name = "frmUsuarios" Or f.Name = "frmProdutos") Then valor = CStr(c.ListIndex)
        End Select
        If Len(valor) > 0 Then EstadoEdicao = EstadoEdicao & c.Name & "=" & Len(valor) & ":" & valor
    Next c
End Function

Public Function Coluna(ByVal valor As String, ByVal largura As Long, Optional ByVal direita As Boolean = False) As String
    Dim espacos As String
    valor = Replace(Replace(Replace(valor, vbTab, " "), vbCr, " "), vbLf, " ")
    ' Preserva todos os dígitos monetários. O texto completo fica no registro e no CSV.
    If Len(valor) > largura And Not direita Then valor = Left$(valor, largura - 1) & "…"
    espacos = Space$(Maior(0, largura - Len(valor)))
    If direita Then Coluna = espacos & valor Else Coluna = valor & espacos
    Coluna = Coluna & "  "
End Function

Public Sub ConfigurarSituacao(ByVal botao As CommandButton, ByVal rotuloEstado As Label, ByVal codigo As Long, ByVal ativo As Boolean)
    botao.Enabled = (codigo > 0)
    botao.Caption = IIf(ativo, "Inativar", "Ativar")
    rotuloEstado.ForeColor = IIf(ativo, RGB(12, 108, 76), RGB(154, 79, 0))
    If codigo = 0 Then rotuloEstado.ForeColor = TEXTO
End Sub

Public Function PodeDescartar(ByVal f As Form, ByVal estado As String) As Boolean
    PodeDescartar = (EstadoEdicao(f) = estado)
    If Not PodeDescartar Then
        PodeDescartar = (MsgBox("Descartar as alterações não salvas?", vbQuestion + vbYesNo + vbDefaultButton2, "SEV - Confirmar") = vbYes)
    End If
End Function

Private Sub CriarIcone(ByVal f As Form, ByVal nome As String)
    Dim icone As VB.PictureBox
    Set icone = f.Controls.Add("VB.PictureBox", nome)
    icone.BorderStyle = 0
    icone.TabStop = False
    icone.AutoRedraw = True
    icone.Font.Name = "Segoe MDL2 Assets"
    icone.Visible = (icone.Font.Name = "Segoe MDL2 Assets")
End Sub

Private Sub DesenharIcone(ByVal f As Form, ByVal nome As String, ByVal x As Single, ByVal y As Single, ByVal glifo As Long, ByVal fundoIcone As Long, ByVal cor As Long)
    Dim icone As VB.PictureBox, simbolo As String
    Set icone = f.Controls(nome)
    icone.Move x * 15 * mEscala, y * 15 * mEscala, 24 * 15 * mEscala, 24 * 15 * mEscala
    icone.Font.Size = 14 * mEscala
    icone.BackColor = fundoIcone
    icone.ForeColor = cor
    icone.Cls
    simbolo = ChrW$(glifo)
    EscreverSimbolo icone.hDC, 1, 1, StrPtr(simbolo), 1
    icone.Refresh
End Sub

Public Sub DestacarMenu(ByVal f As Form, ByVal indice As Integer)
    Dim marcador As Label, referencia As VB.PictureBox
    Set marcador = f.Controls("uiAtivo")
    marcador.Visible = (indice >= 0)
    If indice < 0 Then Exit Sub
    Set referencia = f.Controls("uiIcone" & indice)
    marcador.Tag = CStr(indice)
    marcador.Move 0, referencia.Top, 60, referencia.Height
    marcador.ZOrder 0
    marcador.Refresh
End Sub
