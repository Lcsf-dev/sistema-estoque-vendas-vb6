Attribute VB_Name = "modInterface"
Option Explicit

' Posicionamento em unidades lógicas de 96 DPI. O VB6/Windows converte twips
' para a escala do sistema. Não usamos subclassificação nem OCX externo.
Private Declare Function EnviarMensagem Lib "user32" Alias "SendMessageA" (ByVal identificadorJanela As Long, ByVal mensagem As Long, ByVal parametroPalavra As Long, ByVal parametroLongo As Long) As Long
Private Declare Function EstiloJanela Lib "user32" Alias "GetWindowLongA" (ByVal janela As Long, ByVal indice As Long) As Long
Private Declare Function AplicarEstilo Lib "user32" Alias "SetWindowLongA" (ByVal janela As Long, ByVal indice As Long, ByVal estilo As Long) As Long
Private Declare Function EscreverSimbolo Lib "gdi32" Alias "TextOutW" (ByVal contexto As Long, ByVal x As Long, ByVal y As Long, ByVal textoUnicode As Long, ByVal tamanho As Long) As Long
Private mOrganizando As Boolean
Private mEscala As Single
Private Const SLOGAN As String = "Controle hoje. Cresça amanhã."
Private Const FUNDO As Long = &HF9F5F1
Private Const TEXTO As Long = &H33251B
Private Const SUAVE As Long = &H624C38
Private Const AZUL As Long = &H4A2B14
Private Const DESTAQUE As Long = &HF6DFCB

Private Function Menor(ByVal primeiroValor As Single, ByVal segundoValor As Single) As Single
    If primeiroValor < segundoValor Then
        Menor = primeiroValor
    Else
        Menor = segundoValor
    End If
End Function

Private Function Maior(ByVal primeiroValor As Single, ByVal segundoValor As Single) As Single
    If primeiroValor > segundoValor Then
        Maior = primeiroValor
    Else
        Maior = segundoValor
    End If
End Function

' Converte as medidas lógicas em twips. Os botões marcados como ícone reservam
' espaço para o desenho associado ao comando.
Private Sub Posicionar(ByVal formulario As Form, ByVal nome As String, ByVal x As Single, ByVal y As Single, ByVal largura As Single, ByVal altura As Single)
    Dim controle As Control

    Set controle = formulario.Controls(nome)
    If Left$(nome, 7) = "uiTraco" Then
        controle.Move x * 15 * mEscala, y * 15 * mEscala, largura * 15 * mEscala, altura * 15 * mEscala
        Exit Sub
    End If
    If Left$(nome, 3) = "cmd" And controle.Tag = "icone" Then
        Dim glifo As Long

        Select Case nome
            Case "cmdSalvar"
                glifo = &HE74E
            Case "cmdNovo", "cmdLimpar"
                glifo = &HE710
            Case "cmdFechar"
                glifo = &HE72B
            Case "cmdCopiaSeguranca"
                glifo = &HE896
            Case "cmdCancelarVenda"
                glifo = &HE711
            Case "cmdEntrar"
                glifo = &HE72A
            Case Else
                glifo = &HE73E
        End Select
        DesenharIcone formulario, "ui" & nome, x, y + (altura - 24) / 2, glifo, FUNDO, AZUL
        x = x + 30
        largura = largura - 30
    End If
    If TypeOf controle Is ComboBox Then
        controle.Move x * 15 * mEscala, y * 15 * mEscala, Maior(20, largura) * 15 * mEscala
    Else
        controle.Move x * 15 * mEscala, y * 15 * mEscala, Maior(20, largura) * 15 * mEscala, Maior(16, altura) * 15 * mEscala
    End If
End Sub

' O tamanho inicial fica em Tag para recalcular a fonte sem acumular arredondamentos.
Private Sub Rotulo(ByVal formulario As Form, ByVal nome As String, ByVal textoRotulo As String, Optional ByVal tamanho As Single = 10.5, Optional ByVal negrito As Boolean = False, Optional ByVal cor As Long = TEXTO)
    Dim controle As VB.Label

    Set controle = formulario.Controls.Add("VB.Label", nome)
    controle.Caption = textoRotulo
    controle.BackStyle = 0
    controle.ForeColor = cor
    controle.Font.Name = IIf(negrito, "Segoe UI Semibold", "Segoe UI")
    controle.Font.Size = tamanho
    controle.Tag = CStr(tamanho)
    controle.Font.Bold = negrito
    controle.Visible = True
    controle.ZOrder 0
End Sub

' Usa rótulos como fundos das seções para manter os controles nativos do formulário.
Private Sub Painel(ByVal formulario As Form, ByVal nome As String, ByVal cor As Long)
    Dim controle As VB.Label

    Set controle = formulario.Controls.Add("VB.Label", nome)
    controle.Caption = ""
    controle.BackStyle = 1
    controle.BackColor = cor
    controle.Visible = True
    controle.ZOrder 1
    If Left$(nome, 7) = "uiTraco" Then
        controle.ZOrder 0
    End If
End Sub

' Prepara o tema e cria os controles auxiliares uma vez na carga. O redimensionamento
' posterior procura esses controles pelos mesmos nomes.
Public Sub PrepararVisual(ByVal formulario As Form)
    Dim controle As Control, indiceItem As Long, titulos As Variant

    formulario.ScaleMode = vbTwips
    If Left$(formulario.Caption, 6) <> "SEV - " Then
        formulario.Caption = "SEV - " & formulario.Caption
    End If
    formulario.BackColor = FUNDO
    formulario.Font.Name = "Segoe UI"
    formulario.Font.Size = 10.5
    formulario.KeyPreview = True
    For Each controle In formulario.Controls
        If TypeOf controle Is Image Then
            GoTo ProximoControle
        End If
        controle.Font.Name = "Segoe UI"
        controle.Font.Size = 10.5
        If TypeOf controle Is Label Then
            controle.BackStyle = 0
            controle.ForeColor = SUAVE
            Select Case controle.Name
                Case "lblNome", "lblUsuario", "lblNomeRazao", "lblQuantidade", "lblPrecoVenda", "lblPreco", "lblPerfil"
                    If InStr(controle.Caption, "*") = 0 Then
                        controle.Caption = controle.Caption & " *"
                    End If
            End Select
        ElseIf TypeOf controle Is CommandButton Then
            ' BS_FLAT mantém o botão nativo, foco, Tab e teclas de acesso.
            AplicarEstilo controle.hwnd, -16, EstiloJanela(controle.hwnd, -16) Or &H8000&
            If formulario.Name <> "frmPrincipal" Then
                Select Case controle.Name
                    Case "cmdSalvar", "cmdNovo", "cmdLimpar", "cmdFechar", "cmdFinalizar", "cmdEntrar", "cmdCopiaSeguranca", "cmdGravar", "cmdAbrir", "cmdMovimentar", "cmdFecharCaixa", "cmdCancelarVenda"
                        controle.Tag = "icone"
                End Select
            End If
            controle.BackColor = RGB(225, 234, 244)
            controle.Font.Name = "Segoe UI Semibold"
            Select Case controle.Name
                Case "cmdSalvar", "cmdFinalizar", "cmdEntrar", "cmdGravar", "cmdAbrir", "cmdAdicionar", "cmdPagamento"
                    controle.BackColor = DESTAQUE
                Case "cmdCancelarVenda", "cmdSituacao", "cmdRemover", "cmdRemoverPagamento"
                    controle.BackColor = RGB(252, 230, 227)
            End Select
            Select Case controle.Name
                Case "cmdSalvar"
                    controle.Caption = "&Salvar  [F2]"
                Case "cmdPesquisar"
                    controle.Caption = "&Pesquisar  [F3]"
                Case "cmdNovo", "cmdLimpar"
                    controle.Caption = "&Novo  [F4]"
                Case "cmdAdicionar"
                    controle.Caption = "&Adicionar  [F4]"
                Case "cmdFinalizar"
                    controle.Caption = "&Finalizar venda  [F9]"
                Case "cmdFechar"
                    controle.Caption = "&Fechar"
            End Select
        ElseIf TypeOf controle Is CheckBox Then
            controle.BackColor = vbWhite
            controle.ForeColor = TEXTO
        Else
            controle.BackColor = vbWhite
            controle.ForeColor = TEXTO
            If TypeOf controle Is ListBox Then
                ' Permite ler linhas extensas também nos relatórios nativos.
                controle.Font.Name = "Consolas"
                EnviarMensagem controle.hwnd, &H194, 0, 0
            End If
        End If

ProximoControle:
    Next controle
    Dim comIcones As New Collection, elemento As Variant

    For Each controle In formulario.Controls
        If controle.Tag = "icone" Then
            comIcones.Add controle.Name
        End If
    Next controle
    For Each elemento In comIcones
        CriarIcone formulario, "ui" & elemento
    Next elemento
    Rotulo formulario, "uiTitulo", Replace(formulario.Caption, "SEV - ", ""), 23, True
    Rotulo formulario, "uiSubtitulo", "SEV  /  Gestão de estoque e vendas", 10.5, False, SUAVE
    Select Case formulario.Name
        Case "frmPrincipal"
            Painel formulario, "uiLateral", AZUL
            Rotulo formulario, "uiSigla", "SEV", 19.5, True, vbWhite
            Rotulo formulario, "uiNomeSistema", "Sistema de Estoque e Vendas", 8.25, False, vbWhite
            Rotulo formulario, "uiOperacoes", "OPERAÇÕES", 10, True, vbWhite
            Painel formulario, "uiAtivo", RGB(23, 184, 214)
            formulario.Controls("uiAtivo").Visible = False
            For indiceItem = 0 To 11
                CriarIcone formulario, "uiIcone" & indiceItem
            Next indiceItem
            Rotulo formulario, "uiCadastros", "CADASTROS", 10, True, vbWhite
            Rotulo formulario, "uiAdmin", "ADMINISTRAÇÃO", 10, True, vbWhite
            Rotulo formulario, "uiDiagnostico", "", 14, False, AZUL
            formulario.Controls("uiDiagnostico").Visible = False
            Rotulo formulario, "uiRecentes", "Vendas recentes", 13, True
            Rotulo formulario, "uiAlertas", "Estoque no mínimo", 13, True
            Rotulo formulario, "uiVendas", "", 10
            Rotulo formulario, "uiMinimo", "", 10
            For indiceItem = 0 To 6
                Painel formulario, "uiBarra" & indiceItem, RGB(37, 99, 235)
                Rotulo formulario, "uiDia" & indiceItem, "", 9, False, SUAVE
            Next indiceItem
            formulario.Controls("uiTitulo").Caption = "Visão geral"
            formulario.Controls("uiSubtitulo").Caption = SLOGAN
            Rotulo formulario, "uiEstabelecimento", "Meu estabelecimento", 16, True
            Rotulo formulario, "uiUsuario", NomeUsuarioAtual & "  /  " & PerfilAtual, 10.5
            Rotulo formulario, "uiHoje", Format$(Date, "dd/mm/yyyy"), 10.5
            Rotulo formulario, "uiAtalhos", "Operações do dia", 17, True
            Rotulo formulario, "uiOrientacao", "Escolha uma operação para começar. Use o menu lateral para acessar os cadastros.", 11
            titulos = Array("VENDAS HOJE", "TOTAL VENDIDO", "ESTOQUE NO MÍNIMO", "CAIXAS ABERTOS")
            For indiceItem = 0 To 3
                Painel formulario, "uiCartao" & indiceItem, vbWhite
                Painel formulario, "uiTraco" & indiceItem, RGB(23, 184, 214)
                Rotulo formulario, "uiLegenda" & indiceItem, CStr(titulos(indiceItem)), 9.5, True, SUAVE
                Rotulo formulario, "uiValor" & indiceItem, "--", 24, True
            Next indiceItem
            formulario.cmdPDV.Caption = "&Nova venda  [F9]"
            formulario.cmdPDV.BackColor = DESTAQUE
            formulario.cmdCaixa.Caption = "&Gerenciar caixa"
            formulario.cmdEstoque.Caption = "&Estoque"
            formulario.cmdConsultas.Caption = "&Relatórios"
            formulario.cmdAbrirServicos.Caption = "Serviços"
            formulario.cmdUsuarios.Caption = "Usuários"
            formulario.cmdConfiguracoes.Caption = "Configurações"
            formulario.cmdTestarConexao.Caption = "Diagnóstico"
            formulario.cmdAtualizarPainel.Caption = "Atualizar indicadores"
            For Each controle In formulario.Controls
                If TypeOf controle Is CommandButton Then
                    If controle.Name <> "cmdPDV" Then
                        controle.BackColor = RGB(224, 235, 249)
                    End If
                End If
            Next controle
            formulario.Width = 1180 * 15
            formulario.Height = 770 * 15
        Case "frmPDV"
            formulario.Controls("uiTitulo").Caption = "Frente de caixa"
            formulario.Controls("uiSubtitulo").Caption = "F3 Pesquisar  /  F4 Adicionar item  /  F9 Finalizar venda"
            Painel formulario, "uiPagamentoFundo", vbWhite
            Rotulo formulario, "uiPagamentoTitulo", "Pagamento", 17, True
            Rotulo formulario, "uiTotalLegenda", "TOTAL DA VENDA", 10, True
            Rotulo formulario, "uiPago", "Pago   R$ 0,00", 11
            Rotulo formulario, "uiFalta", "Falta   R$ 0,00", 11
            Rotulo formulario, "uiTroco", "Troco   R$ 0,00", 17, True, RGB(14, 116, 101)
            Rotulo formulario, "uiItensTitulo", "Tipo   /   Descrição                         Qtd.       Preço       Subtotal", 11, True
            formulario.lblTotal.Font.Size = 25
            formulario.lblTotal.Font.Bold = True
            formulario.lblTotal.ForeColor = AZUL
            formulario.cmdNova.Caption = "&Nova venda"
            formulario.Width = 1200 * 15
            formulario.Height = 810 * 15
        Case "frmCategorias", "frmClientes", "frmFornecedores", "frmProdutos", "frmServicos"
            Painel formulario, "uiListaFundo", vbWhite
            Painel formulario, "uiEdicaoFundo", vbWhite
            Rotulo formulario, "uiColunas", "", 10, True, SUAVE
            Rotulo formulario, "uiEdicao", "Dados do cadastro", 14, True
            formulario.Controls("uiSubtitulo").Caption = "F3 Pesquisar  /  F2 Salvar  /  F4 Novo cadastro"
            formulario.Width = 1080 * 15
            formulario.Height = 750 * 15
        Case "frmAcesso"
            formulario.Controls("uiTitulo").Visible = False
            Rotulo formulario, "uiEstado", "SEV 1.3  |  Conectando...", 10, False, SUAVE
            formulario.Controls("uiEstado").Alignment = 2
            formulario.Controls("uiSubtitulo").Alignment = 2
            formulario.Controls("uiSubtitulo").Caption = SLOGAN
            Rotulo formulario, "uiSigla", "SEV", 31.5, True, AZUL
            Rotulo formulario, "uiNomeSistema", "Sistema de Estoque e Vendas", 12, False, AZUL
            formulario.cmdEntrar.Default = True
            formulario.Width = 580 * 15
            formulario.Height = 730 * 15
        Case Else
            Select Case formulario.Name
                Case "frmUsuarios"
                    titulos = Array("Usuários", "Dados e permissões", "Alteração de senha")
                    formulario.Controls("uiSubtitulo").Caption = "F2 Salvar   /   F4 Novo usuário   /   ESC Fechar"
                    Rotulo formulario, "uiPerfis", "", 10, False, SUAVE
                    Rotulo formulario, "uiCabUsuarios", "", 11, False, AZUL
                Case "frmCaixa"
                    titulos = Array("Abertura", "Caixa aberto", "Suprimento ou sangria", "Fechamento")
                    formulario.Controls("uiSubtitulo").Caption = "Confira o terminal e os valores antes de confirmar."
                    Rotulo formulario, "uiDiferenca", "", 11, True
                Case "frmConfiguracoes"
                    titulos = Array("Estabelecimento", "Regras comerciais", "Backup e recuperação")
                    formulario.Controls("uiSubtitulo").Caption = "Apenas administradores podem alterar estas configurações."
                    Rotulo formulario, "uiRestauracao", "Restaure com o SEV fechado, seguindo o guia de recuperação.", 10, False, SUAVE
                Case "frmEstoque"
                    titulos = Array("Selecionar produto", "Movimentação")
                    Rotulo formulario, "uiBusca", "Nome ou código de barras"
                    formulario.lblProduto.Caption = "Produto *"
                Case "frmConsultas"
                    titulos = Array("Consulta por período", "Detalhes da venda", "Cancelamento e estorno")
                    formulario.Controls("uiSubtitulo").Caption = "Vendas   /   Estoque   /   Caixa   /   Relatórios   /   Auditoria"
                    Rotulo formulario, "uiLinhas", "Escolha uma consulta e pressione F3.", 10, False, SUAVE
            End Select
            For indiceItem = 0 To UBound(titulos)
                Painel formulario, "uiFundo" & indiceItem, vbWhite
                Rotulo formulario, "uiSecao" & indiceItem, CStr(titulos(indiceItem)), 14, True, AZUL
            Next indiceItem
            formulario.Width = 1120 * 15
            formulario.Height = 770 * 15
    End Select
    ' Cabe na área útil aproximada; a barra de tarefas permanece acessível.
    formulario.Width = Menor(formulario.Width, Screen.Width - 300)
    formulario.Height = Menor(formulario.Height, Screen.Height - 1100)
    formulario.Move (Screen.Width - formulario.Width) / 2, Maior(0, (Screen.Height - formulario.Height - 600) / 2)
End Sub

' Ajustar o tamanho da janela pode disparar outro Resize. A trava evita reentrada
' enquanto a escala e as posições dos controles estão sendo recalculadas.
Public Sub OrganizarVisual(ByVal formulario As Form)
    Dim larguraUtil As Single, alturaUtil As Single, larguraMinima As Single, alturaMinima As Single
    Dim controle As Control, fonte As Single

    If mOrganizando Or formulario.WindowState = vbMinimized Then
        Exit Sub
    End If
    mOrganizando = True
    On Error GoTo Falha

    larguraMinima = 940
    alturaMinima = 640
    If formulario.Name = "frmUsuarios" Or formulario.Name = "frmConsultas" Or formulario.Name = "frmCaixa" Then
        larguraMinima = 1080
        alturaMinima = 710
    End If
    If formulario.Name = "frmPDV" Then
        larguraMinima = 1120
        alturaMinima = 800
    End If
    Select Case formulario.Name
        Case "frmProdutos", "frmCategorias", "frmClientes", "frmFornecedores", "frmServicos"
            alturaMinima = 740
    End Select
    If formulario.Name = "frmPrincipal" Then
        larguraMinima = 1040
        alturaMinima = 660
    End If
    If formulario.Name = "frmAcesso" Then
        larguraMinima = 550
        alturaMinima = 545
    End If
    If formulario.Name = "frmAcesso" Then
        If formulario.Controls("txtNome").Visible Then
            alturaMinima = 700
        End If
    End If
    If formulario.WindowState = vbNormal Then
        If formulario.Width < Menor(larguraMinima * 15, Screen.Width - 300) Then
            formulario.Width = Menor(larguraMinima * 15, Screen.Width - 300)
        End If
        If formulario.Height < Menor(alturaMinima * 15, Screen.Height - 1100) Then
            formulario.Height = Menor(alturaMinima * 15, Screen.Height - 1100)
        End If
    End If
    larguraUtil = formulario.ScaleWidth / 15
    alturaUtil = formulario.ScaleHeight / 15
    mEscala = 1
    Select Case formulario.Name
        Case "frmPrincipal"
            mEscala = Menor(1.35, Maior(1, Menor(larguraUtil / 1164, alturaUtil / 731)))
        Case "frmPDV"
            mEscala = Menor(1.2, Maior(1, Menor(larguraUtil / 1184, alturaUtil / 771)))
        Case "frmAcesso"
            mEscala = 1
        Case Else
            mEscala = Menor(1.25, Maior(1, Menor(larguraUtil / 1080, alturaUtil / 711)))
    End Select
    ' Quando a área útil é menor, reduza a grade inteira para preservar o rodapé.
    If formulario.Name = "frmPrincipal" Then
        alturaMinima = 690
    End If
    If formulario.Name = "frmAcesso" Then
        alturaMinima = IIf(formulario.Controls("txtNome").Visible, 650, 505)
    End If
    mEscala = Menor(mEscala, Menor(larguraUtil / larguraMinima, alturaUtil / alturaMinima))
    If mEscala <= 0 Then
        GoTo Saida
    End If
    larguraUtil = larguraUtil / mEscala
    alturaUtil = alturaUtil / mEscala
    fonte = Menor(12, Maior(11, 11 + (larguraUtil - 1080) / 800))
    For Each controle In formulario.Controls
        If Left$(controle.Name, 2) = "ui" Then
            If TypeOf controle Is Label And controle.Name <> "uiAtivo" And Left$(controle.Name, 7) <> "uiBarra" Then
                If IsNumeric(controle.Tag) Then
                    controle.Font.Size = CSng(controle.Tag) * mEscala
                End If
            End If
        ElseIf controle.Name <> "lblTotal" Then
            controle.Font.Size = fonte * mEscala
            If TypeOf controle Is ListBox Then
                EnviarMensagem controle.hwnd, &H1A0, 0, CLng(26 * mEscala * 15 / Screen.TwipsPerPixelY)
            End If
            If formulario.Name = "frmPrincipal" And controle.Left < 240 * 15 * mEscala Then
                controle.Font.Size = 10.5 * mEscala
            End If
        End If
    Next controle
    formulario.Controls("uiTitulo").Font.Size = 23 * mEscala
    formulario.Controls("uiSubtitulo").Font.Size = 11 * mEscala
    If formulario.Name <> "frmAcesso" Then
        formulario.Controls("uiTitulo").Font.Name = "Segoe UI Semibold"
    End If
    Posicionar formulario, "uiTitulo", 28, 18, larguraUtil - 56, 38
    Posicionar formulario, "uiSubtitulo", 30, 60, larguraUtil - 60, 24
    Select Case formulario.Name
        Case "frmPrincipal"
            OrganizarPrincipal formulario, larguraUtil, alturaUtil
        Case "frmPDV"
            OrganizarPDV formulario, larguraUtil, alturaUtil
        Case "frmCategorias", "frmClientes", "frmFornecedores", "frmProdutos", "frmServicos"
            OrganizarCadastro formulario, larguraUtil, alturaUtil
        Case "frmAcesso"
            OrganizarAcesso formulario, larguraUtil, alturaUtil
        Case "frmUsuarios"
            OrganizarUsuarios formulario, larguraUtil, alturaUtil
        Case "frmCaixa"
            OrganizarCaixa formulario, larguraUtil, alturaUtil
        Case "frmEstoque"
            OrganizarEstoque formulario, larguraUtil, alturaUtil
        Case "frmConfiguracoes"
            OrganizarConfiguracoes formulario, larguraUtil, alturaUtil
        Case "frmConsultas"
            OrganizarConsultas formulario, larguraUtil, alturaUtil
    End Select
    AtualizarRolagem formulario

Saida:
    mOrganizando = False
    Exit Sub

Falha:
    ' Erros de posicionamento não escondem falhas nas operações financeiras.
    RegistrarFalha "modInterface.OrganizarVisual", formulario.Name, Err.Number, Timer, "layout", Nothing
    Debug.Print "Layout " & formulario.Name & ": " & Err.Description
    Resume Saida
End Sub

' Mede as linhas com a fonte da lista para permitir alcançar o texto fora da área visível.
Public Sub AtualizarRolagem(ByVal formulario As Form)
    Dim controle As Control, indiceItem As Long, extensao As Single, fonteAnterior As StdFont

    Set fonteAnterior = formulario.Font
    For Each controle In formulario.Controls
        If TypeOf controle Is ListBox Then
            Set formulario.Font = controle.Font
            extensao = 0
            For indiceItem = 0 To controle.ListCount - 1
                extensao = Maior(extensao, formulario.TextWidth(controle.List(indiceItem)) / Screen.TwipsPerPixelX + 28)
            Next indiceItem
            EnviarMensagem controle.hwnd, &H194, CLng(extensao), 0
        End If
    Next controle
    Set formulario.Font = fonteAnterior
End Sub

' Distribui atalhos, indicadores e barras do painel. Cada barra usa a proporção
' do total diário em relação ao maior valor do período, guardada em Tag.
Private Sub OrganizarPrincipal(ByVal formulario As Form, ByVal larguraUtil As Single, ByVal alturaUtil As Single)
    Dim x As Single, largura As Single, cartao As Single, indiceItem As Long, nomes As Variant, y As Single

    x = 264
    largura = larguraUtil - x - 30
    cartao = (largura - 42) / 4
    formulario.Controls("uiEstabelecimento").Font.Size = 16 * mEscala
    formulario.Controls("uiUsuario").Font.Size = 10.5 * mEscala
    formulario.Controls("uiAtalhos").Font.Size = 17 * mEscala
    formulario.Controls("uiOrientacao").Font.Size = 11 * mEscala
    Posicionar formulario, "uiLateral", 0, 0, 232, alturaUtil
    Dim icones As Variant, botao As CommandButton, linha As Single

    ' Escolhe o maior cubo que cabe sem ampliação. A imagem conserva a resolução do FRX.
    Dim cubo As VB.Image, lado As Single
    lado = 57 * 15 * mEscala
    formulario.uiLogoGrande.Visible = (formulario.uiLogoGrande.Width <= lado + Screen.TwipsPerPixelX / 2)
    formulario.uiLogo.Visible = Not formulario.uiLogoGrande.Visible
    If formulario.uiLogoGrande.Visible Then
        Set cubo = formulario.uiLogoGrande
    Else
        Set cubo = formulario.uiLogo
    End If
    cubo.Move 36.5 * 15 * mEscala - cubo.Width / 2, 37.5 * 15 * mEscala - cubo.Height / 2
    Posicionar formulario, "uiSigla", 70, 9, 158, 34
    Posicionar formulario, "uiNomeSistema", 71, 45, 158, 21
    Posicionar formulario, "uiOperacoes", 18, 74, 194, 22
    Posicionar formulario, "uiCadastros", 18, 266, 194, 22
    Posicionar formulario, "uiAdmin", 18, 497, 194, 22
    Posicionar formulario, "cmdRegistros", 12, 644, 208, 33
    nomes = Array("cmdProdutos", "cmdCategorias", "cmdClientes", "cmdFornecedores", "cmdAbrirServicos", "cmdUsuarios", "cmdConfiguracoes", "cmdTestarConexao")
    icones = Array(&HE7BF, &HE8C7, &HE7B8, &HE9D2, &HE719, &HE8FD, &HE716, &HE7C1, &HE90F, &HE77B, &HE713, &HE9D9)
    For indiceItem = 0 To 11
        linha = 99 + indiceItem * 40 + IIf(indiceItem >= 4, 32, 0) + IIf(indiceItem >= 9, 32, 0)
        If indiceItem <= 3 Then
            Set botao = formulario.cmdOperacao(indiceItem)
        Else
            Set botao = formulario.Controls(nomes(indiceItem - 4))
        End If
        botao.Move 46 * 15 * mEscala, linha * 15 * mEscala, 170 * 15 * mEscala, 34 * 15 * mEscala
        botao.Font.Size = 11 * mEscala
        botao.TabIndex = indiceItem + 4
        DesenharIcone formulario, "uiIcone" & indiceItem, 14, linha + 5, CLng(icones(indiceItem)), AZUL, IIf(botao.Enabled, RGB(114, 218, 238), RGB(149, 163, 180))
    Next indiceItem
    If formulario.Controls("uiAtivo").Visible Then
        DestacarMenu formulario, CInt(formulario.Controls("uiAtivo").Tag)
    End If
    Posicionar formulario, "uiTitulo", x, 18, largura - 130, 44
    Posicionar formulario, "uiSubtitulo", x, 64, largura, 24
    Posicionar formulario, "uiHoje", larguraUtil - 146, 32, 120, 24
    Posicionar formulario, "uiEstabelecimento", x, 94, largura * 0.6, 34
    Posicionar formulario, "uiUsuario", x + largura * 0.61, 101, largura * 0.39, 24
    For indiceItem = 0 To 3
        Posicionar formulario, "uiCartao" & indiceItem, x + indiceItem * (cartao + 14), 143, cartao, 104
        Posicionar formulario, "uiTraco" & indiceItem, x + indiceItem * (cartao + 14), 143, cartao, 4
        Posicionar formulario, "uiLegenda" & indiceItem, x + indiceItem * (cartao + 14) + 10, 155, cartao - 16, 36
        Posicionar formulario, "uiValor" & indiceItem, x + indiceItem * (cartao + 14) + 10, 192, cartao - 14, 46
        formulario.Controls("uiValor" & indiceItem).Font.Size = Menor(24, Maior(15, cartao / 11)) * mEscala
        formulario.Controls("uiLegenda" & indiceItem).Font.Size = 9.5 * mEscala
    Next indiceItem
    y = alturaUtil - 163
    Posicionar formulario, "uiAtalhos", x, y, largura, 34
    nomes = Array("cmdPDV", "cmdCaixa", "cmdEstoque", "cmdConsultas")
    For indiceItem = 0 To 3
        Posicionar formulario, CStr(nomes(indiceItem)), x + indiceItem * (cartao + 14), y + 41, cartao, 50
    Next indiceItem
    formulario.Controls("uiOrientacao").Caption = "Vendas em R$  /  últimos 7 dias"
    Posicionar formulario, "uiDiagnostico", x, 270, largura, y - 272
    Posicionar formulario, "uiOrientacao", x, 268, largura * 0.36, 42
    Posicionar formulario, "uiRecentes", x + largura * 0.37, 268, largura * 0.3, 36
    Posicionar formulario, "uiAlertas", x + largura * 0.68, 268, largura * 0.32, 36
    Posicionar formulario, "uiVendas", x + largura * 0.37, 311, largura * 0.29, y - 318
    Posicionar formulario, "uiMinimo", x + largura * 0.68, 311, largura * 0.32, y - 318
    For indiceItem = 0 To 6
        Posicionar formulario, "uiDia" & indiceItem, x, 312 + indiceItem * (y - 322) / 7, 140, 22
        Posicionar formulario, "uiBarra" & indiceItem, x + 140, 314 + indiceItem * (y - 322) / 7, 22, 16
        formulario.Controls("uiBarra" & indiceItem).Width = Maior(15, Val(formulario.Controls("uiBarra" & indiceItem).Tag) * (largura * 0.35 - 142) * 15 * mEscala)
    Next indiceItem
    formulario.cmdPDV.TabIndex = 0
    formulario.cmdCaixa.TabIndex = 1
    formulario.cmdEstoque.TabIndex = 2
    formulario.cmdConsultas.TabIndex = 3
    Posicionar formulario, "lblPainel", x, alturaUtil - 47, largura - 230, 32
    Posicionar formulario, "cmdAtualizarPainel", larguraUtil - 238, alturaUtil - 52, 208, 34
End Sub

' Compartilha a divisão entre pesquisa e edição. A lista de campos e a distribuição
' das colunas variam conforme o cadastro aberto.
Private Sub OrganizarCadastro(ByVal formulario As Form, ByVal larguraUtil As Single, ByVal alturaUtil As Single)
    Dim lista As Single, x As Single, largura As Single, nomes As Variant
    Dim indiceItem As Long, y As Single, coluna As Single, campo As Single, botoes As Variant

    lista = larguraUtil * 0.42
    x = lista + 56
    largura = larguraUtil - x - 42
    formulario.Controls("uiEdicao").Font.Size = 14 * mEscala
    Posicionar formulario, "uiListaFundo", 20, 103, lista + 10, alturaUtil - 182
    Posicionar formulario, "uiEdicaoFundo", x - 16, 103, largura + 32, alturaUtil - 182
    Posicionar formulario, "uiEdicao", x, 119, largura, 30
    If formulario.Name = "frmServicos" Then
        Posicionar formulario, "lblBusca", 34, 120, lista - 24, 25
        formulario.lblBusca.Caption = "Pesquisar serviços"
        Posicionar formulario, "lblTitulo", x, 158, largura, 26
        nomes = Array("Nome", "Descricao", "Preco", "Duracao")
        Posicionar formulario, "lblOrientacao", x, alturaUtil - 177, largura, 42
        Posicionar formulario, "lblSituacaoServico", x, alturaUtil - 130, largura, 36
    Else
        Posicionar formulario, "lblPesquisa", 34, 120, lista - 24, 25
        formulario.lblPesquisa.Caption = "Pesquisar registros"
        Posicionar formulario, "lblRegistro", x, 158, largura, 26
        Select Case formulario.Name
            Case "frmCategorias"
                nomes = Array("Nome")
            Case "frmClientes"
                nomes = Array("Nome", "CPF_CNPJ", "Telefone", "Email", "Endereco")
            Case "frmFornecedores"
                nomes = Array("NomeRazao", "CNPJ", "Telefone", "Email")
            Case "frmProdutos"
                nomes = Array("Nome", "CodigoBarras", "CategoriaID", "FornecedorID", "PrecoCusto", "PrecoVenda", "EstoqueMinimo")
        End Select
    End If
    Posicionar formulario, "txtBusca", 34, 157, lista - 28, 31
    Posicionar formulario, "cmdPesquisar", 34, 199, lista - 28, 34
    Posicionar formulario, "chkInativos", 34, 244, lista - 28, 27
    Cabecalho formulario, "uiColunas", "lstRegistros"
    Posicionar formulario, "uiColunas", 36, 278, lista - 28, 24
    Posicionar formulario, "lstRegistros", 34, 306, lista - 28, alturaUtil - 402
    formulario.txtBusca.TabIndex = 0
    formulario.cmdPesquisar.TabIndex = 1
    formulario.chkInativos.TabIndex = 2
    formulario.lstRegistros.TabIndex = 3
    For indiceItem = 0 To UBound(nomes)
        y = 207 + (indiceItem \ 2) * 87
        coluna = x + (indiceItem Mod 2) * (largura + 20) / 2
        campo = (largura - 20) / 2
        If indiceItem = 0 Then
            y = 207
            coluna = x
            campo = largura
        Else
            y = 294 + ((indiceItem - 1) \ 2) * 87
            coluna = x + ((indiceItem - 1) Mod 2) * (largura + 20) / 2
        End If
        If formulario.Name = "frmServicos" Then
            If indiceItem = 1 Then
                y = 294
                coluna = x
                campo = largura
            End If
            If indiceItem >= 2 Then
                y = 436
                coluna = x + (indiceItem - 2) * (largura + 20) / 2
            End If
        End If
        Posicionar formulario, "lbl" & nomes(indiceItem), coluna, y, campo, 24
        Posicionar formulario, "txt" & nomes(indiceItem), coluna, y + 29, campo, 33
        formulario.Controls("txt" & nomes(indiceItem)).TabIndex = 4 + indiceItem
    Next indiceItem
    If formulario.Name = "frmServicos" Then
        Posicionar formulario, "txtDescricao", x, 323, largura, 89
        formulario.lblDuracao.Caption = "Duração (minutos)"
    End If
    If formulario.Name = "frmProdutos" Then
        Posicionar formulario, "lblSaldo", x, alturaUtil - 151, largura, 52
    End If
    botoes = Array("cmdSalvar", "cmdNovo", "cmdSituacao", "cmdFechar")
    If formulario.Name = "frmServicos" Then
        botoes(1) = "cmdLimpar"
    End If
    For indiceItem = 0 To 3
        Posicionar formulario, CStr(botoes(indiceItem)), 24 + indiceItem * (larguraUtil - 36) / 4, alturaUtil - 60, (larguraUtil - 84) / 4, 38
        formulario.Controls(botoes(indiceItem)).TabIndex = 20 + indiceItem
    Next indiceItem
End Sub

' Reserva áreas distintas para o carrinho e os pagamentos para manter o total
' e os comandos de conclusão visíveis durante o atendimento.
Private Sub OrganizarPDV(ByVal formulario As Form, ByVal larguraUtil As Single, ByVal alturaUtil As Single)
    Dim direita As Single, x As Single, esquerda As Single, largura As Single, rodape As Single

    direita = Maior(330, Menor(440, larguraUtil * 0.3))
    x = larguraUtil - direita - 24
    formulario.lblTotal.Font.Size = 25 * mEscala
    formulario.Controls("uiTroco").Font.Size = 17 * mEscala
    formulario.Controls("uiPago").Font.Size = 11 * mEscala
    formulario.Controls("uiFalta").Font.Size = 11 * mEscala
    formulario.Controls("uiPagamentoTitulo").Font.Size = 17 * mEscala
    Cabecalho formulario, "uiItensTitulo", "lstItens"
    esquerda = x - 48
    largura = direita - 32
    rodape = alturaUtil - 74
    Posicionar formulario, "uiPagamentoFundo", x, 100, direita, alturaUtil - 120
    Posicionar formulario, "uiPagamentoTitulo", x + 16, 116, largura, 29
    Posicionar formulario, "uiTotalLegenda", x + 16, 157, largura, 24
    Posicionar formulario, "lblTotal", x + 16, 185, largura, 48
    Posicionar formulario, "uiPago", x + 16, 240, largura, 23
    Posicionar formulario, "uiFalta", x + 16, 269, largura, 23
    Posicionar formulario, "uiTroco", x + 16, 303, largura, 35
    Posicionar formulario, "lblForma", x + 16, 352, largura, 22
    Posicionar formulario, "cboForma", x + 16, 378, largura, 32
    Posicionar formulario, "lblValor", x + 16, 421, (largura - 14) / 2, 38
    Posicionar formulario, "lblRecebido", x + 23 + largura / 2, 421, (largura - 14) / 2, 38
    formulario.lblValor.Caption = "Valor do pagamento (R$)"
    formulario.lblRecebido.Caption = "Recebido (R$)"
    Posicionar formulario, "txtValor", x + 16, 462, (largura - 14) / 2, 32
    Posicionar formulario, "txtRecebido", x + 23 + largura / 2, 462, (largura - 14) / 2, 32
    Posicionar formulario, "cmdPagamento", x + 16, 507, largura, 35
    Posicionar formulario, "lstPagamentos", x + 16, 553, largura, Maior(40, alturaUtil - 716)
    Posicionar formulario, "cmdRemoverPagamento", x + 16, alturaUtil - 148, largura, 29
    Posicionar formulario, "cmdFinalizar", x + 16, alturaUtil - 102, largura, 54
    Posicionar formulario, "lblCaixa", 24, 111, (esquerda - 16) / 2, 24
    Posicionar formulario, "cboCaixa", 24, 141, (esquerda - 16) / 2, 32
    Posicionar formulario, "lblCliente", 32 + esquerda / 2, 111, (esquerda - 16) / 2, 24
    Posicionar formulario, "cboCliente", 32 + esquerda / 2, 141, (esquerda - 16) / 2, 32
    Posicionar formulario, "lblTipo", 24, 193, 128, 23
    Posicionar formulario, "cboTipo", 24, 223, 128, 32
    Posicionar formulario, "lblBusca", 168, 193, esquerda - 144, 23
    Posicionar formulario, "txtBusca", 168, 223, esquerda - 310, 33
    Posicionar formulario, "cmdPesquisar", esquerda - 124, 221, 148, 36
    Posicionar formulario, "lblItem", 24, 276, esquerda - 278, 23
    Posicionar formulario, "cboItem", 24, 306, esquerda - 278, 33
    Posicionar formulario, "lblQuantidade", esquerda - 236, 276, 105, 23
    Posicionar formulario, "txtQuantidade", esquerda - 236, 306, 105, 33
    Posicionar formulario, "cmdAdicionar", esquerda - 114, 304, 138, 37
    Posicionar formulario, "uiItensTitulo", 24, 362, esquerda, 27
    Posicionar formulario, "lstItens", 24, 400, esquerda, Maior(120, alturaUtil - 571)
    Posicionar formulario, "cmdRemover", 24, alturaUtil - 150, 168, 35
    Posicionar formulario, "lblDesconto", esquerda - 200, alturaUtil - 155, 224, 22
    Posicionar formulario, "txtDesconto", esquerda - 200, alturaUtil - 129, 224, 33
    Posicionar formulario, "cmdNova", 24, rodape, 200, 43
    Posicionar formulario, "cmdFechar", esquerda - 144, rodape, 168, 43
End Sub

' A primeira configuração precisa de espaço adicional para o nome e a confirmação de senha.
Private Sub OrganizarAcesso(ByVal formulario As Form, ByVal larguraUtil As Single, ByVal alturaUtil As Single)
    Dim x As Single, largura As Single, y As Single

    largura = Menor(450, larguraUtil - 80)
    x = (larguraUtil - largura) / 2
    ' Centraliza a marca mantendo o cubo em pixels nativos e o texto em Segoe UI.
    Dim inicioMarca As Single
    inicioMarca = (larguraUtil - 310) / 2
    formulario.uiLogo.Move inicioMarca * 15 * mEscala, 57 * 15 * mEscala - formulario.uiLogo.Height / 2
    Posicionar formulario, "uiSigla", inicioMarca + 96, 12, 215, 56
    Posicionar formulario, "uiNomeSistema", inicioMarca + 98, 69, 224, 30
    Posicionar formulario, "uiSubtitulo", x, 105, largura, 26
    Posicionar formulario, "uiEstado", x, alturaUtil - 36, largura, 24
    y = 142
    If formulario.txtNome.Visible Then
        Posicionar formulario, "lblNome", x, y, largura, 24
        Posicionar formulario, "txtNome", x, y + 29, largura, 34
        y = y + 72
    End If
    Posicionar formulario, "lblUsuario", x, y, largura, 24
    Posicionar formulario, "txtUsuario", x, y + 29, largura, 36
    y = y + 72
    Posicionar formulario, "lblSenha", x, y, largura, 24
    Posicionar formulario, "txtSenha", x, y + 29, largura, 36
    y = y + 72
    If formulario.txtConfirmacao.Visible Then
        Posicionar formulario, "lblConfirmacao", x, y, largura, 24
        Posicionar formulario, "txtConfirmacao", x, y + 29, largura, 34
        y = y + 72
    End If
    Posicionar formulario, "chkMostrar", x, y, largura, 26
    Posicionar formulario, "cmdEntrar", x, y + 34, largura, 46
    Posicionar formulario, "lblAviso", x, y + 87, largura, 52
End Sub

' O mesmo índice identifica o fundo e o título de uma seção criada durante a preparação.
Private Sub Secao(ByVal formulario As Form, ByVal indice As Long, ByVal x As Single, ByVal y As Single, ByVal largura As Single, ByVal altura As Single)
    Posicionar formulario, "uiFundo" & indice, x, y, largura, altura
    Posicionar formulario, "uiSecao" & indice, x + 18, y + 10, largura - 36, 30
    formulario.Controls("uiSecao" & indice).Font.Size = 14 * mEscala
End Sub

' O sufixo liga o rótulo ao campo. O prefixo permite posicionar também listas de seleção.
Private Sub Campo(ByVal formulario As Form, ByVal nome As String, ByVal x As Single, ByVal y As Single, ByVal largura As Single, Optional ByVal prefixo As String = "txt")
    Posicionar formulario, "lbl" & nome, x, y, largura, 24
    Posicionar formulario, prefixo & nome, x, y + 26, largura, 32
End Sub

' Mantém a seleção do usuário separada da edição da conta e da consulta de permissões.
Private Sub OrganizarUsuarios(ByVal formulario As Form, ByVal larguraUtil As Single, ByVal alturaUtil As Single)
    Dim x As Single, largura As Single, metade As Single

    x = larguraUtil * 0.52
    largura = larguraUtil - x - 56
    metade = (largura - 16) / 2
    Secao formulario, 0, 20, 96, x - 36, alturaUtil - 116
    Posicionar formulario, "uiCabUsuarios", 38, 149, x - 70, 25
    Posicionar formulario, "lstUsuarios", 38, 177, x - 72, alturaUtil - 218
    Cabecalho formulario, "uiCabUsuarios", "lstUsuarios"
    Secao formulario, 1, x, 96, largura + 36, 305
    Secao formulario, 2, x, 416, largura + 36, alturaUtil - 506
    x = x + 18
    Campo formulario, "Nome", x, 147, largura
    Campo formulario, "Usuario", x, 218, metade
    Campo formulario, "Perfil", x + metade + 16, 218, metade, "cbo"
    Posicionar formulario, "chkAtivo", x, 286, largura, 28
    Posicionar formulario, "uiPerfis", x, 322, largura, 66
    Campo formulario, "Senha", x, 461, largura
    Campo formulario, "Confirmacao", x, 534, largura
    Posicionar formulario, "cmdSalvar", x, alturaUtil - 68, metade, 40
    Posicionar formulario, "cmdNovo", x + metade + 16, alturaUtil - 68, metade, 40
End Sub

' Agrupa os campos de abertura, movimentação e conferência para distinguir os valores de cada etapa.
Private Sub OrganizarCaixa(ByVal formulario As Form, ByVal larguraUtil As Single, ByVal alturaUtil As Single)
    Dim lado As Single, x As Single, largura As Single, meio As Single

    lado = (larguraUtil - 56) / 2
    x = lado + 54
    largura = lado - 36
    meio = (largura - 16) / 2
    Secao formulario, 0, 20, 96, lado, 230
    Secao formulario, 1, x - 18, 96, lado, 230
    Secao formulario, 2, 20, 342, lado, alturaUtil - 362
    Secao formulario, 3, x - 18, 342, lado, alturaUtil - 362
    Campo formulario, "Terminal", 38, 149, meio, "cbo"
    Campo formulario, "Inicial", 54 + meio, 149, meio
    Posicionar formulario, "cmdAbrir", 38, 249, largura, 42
    Campo formulario, "Caixa", x, 149, largura - 188, "cbo"
    Posicionar formulario, "cmdAtualizar", x + largura - 176, 173, 176, 36
    Posicionar formulario, "lblResumo", x, 224, largura, 90
    Campo formulario, "Tipo", 38, 399, meio, "cbo"
    Campo formulario, "Valor", 54 + meio, 399, meio
    Campo formulario, "Motivo", 38, 480, largura
    Campo formulario, "Conferido", x, 399, largura
    Posicionar formulario, "uiDiferenca", x, 490, largura, 60
    Posicionar formulario, "cmdMovimentar", 38, alturaUtil - 90, largura, 42
    Posicionar formulario, "cmdFecharCaixa", x, alturaUtil - 90, largura, 42
End Sub

' Mantém a pesquisa do produto junto aos dados do movimento e à previsão de saldo.
Private Sub OrganizarEstoque(ByVal formulario As Form, ByVal larguraUtil As Single, ByVal alturaUtil As Single)
    Dim metade As Single, x As Single

    metade = (larguraUtil - 96) / 2
    x = 58 + metade
    Secao formulario, 0, 20, 96, larguraUtil - 40, 153
    Secao formulario, 1, 20, 265, larguraUtil - 40, alturaUtil - 355
    Posicionar formulario, "uiBusca", 38, 148, metade, 24
    Posicionar formulario, "txtBusca", 38, 174, metade - 164, 32
    Posicionar formulario, "cmdPesquisar", 48 + metade - 164, 172, 154, 36
    Campo formulario, "Produto", x, 148, metade, "cbo"
    Campo formulario, "Tipo", 38, 319, metade, "cbo"
    Campo formulario, "Quantidade", x, 319, metade
    Campo formulario, "Motivo", 38, 405, larguraUtil - 76
    Posicionar formulario, "txtMotivo", 38, 431, larguraUtil - 76, alturaUtil - 545
    Posicionar formulario, "cmdGravar", larguraUtil - 440, alturaUtil - 69, 220, 42
    Posicionar formulario, "cmdFechar", larguraUtil - 205, alturaUtil - 69, 185, 42
End Sub

' Distribui os limites por perfil sem misturar a edição comercial com os comandos de backup.
Private Sub OrganizarConfiguracoes(ByVal formulario As Form, ByVal larguraUtil As Single, ByVal alturaUtil As Single)
    Dim x As Single, largura As Single, indiceItem As Long, nomes As Variant

    x = larguraUtil * 0.56
    largura = x - 72
    Secao formulario, 0, 20, 96, x - 36, 135
    Campo formulario, "Nome", 38, 144, largura
    Secao formulario, 1, 20, 247, x - 36, alturaUtil - 336
    Posicionar formulario, "chkNegativo", 38, 295, largura, 30
    nomes = Array("Administrador", "Gerente", "Vendedor")
    For indiceItem = 0 To 2
        Posicionar formulario, "lbl" & nomes(indiceItem), 38, 353 + 57 * indiceItem, largura - 112, 42
        Posicionar formulario, "txt" & nomes(indiceItem), x - 134, 348 + 57 * indiceItem, 100, 32
    Next indiceItem
    Posicionar formulario, "cmdSalvar", 20, alturaUtil - 69, x - 36, 42
    Secao formulario, 2, x, 96, larguraUtil - x - 20, alturaUtil - 116
    Posicionar formulario, "lblCopiaSeguranca", x + 18, 157, larguraUtil - x - 56, alturaUtil - 369
    Posicionar formulario, "uiRestauracao", x + 18, alturaUtil - 187, larguraUtil - x - 56, 72
    Posicionar formulario, "cmdCopiaSeguranca", x + 18, alturaUtil - 90, larguraUtil - x - 56, 42
End Sub

' Divide o espaço entre filtros, resultados, detalhes e comandos de estorno.
Private Sub OrganizarConsultas(ByVal formulario As Form, ByVal larguraUtil As Single, ByVal alturaUtil As Single)
    Dim x As Single, y As Single, largura As Single

    x = larguraUtil * 0.48
    y = alturaUtil - 254
    largura = larguraUtil - x - 56
    Secao formulario, 0, 20, 96, larguraUtil - 40, y - 112
    Posicionar formulario, "uiLinhas", 285, 112, larguraUtil - 570, 25
    Posicionar formulario, "cmdAnterior", larguraUtil - 274, 104, 112, 33
    Posicionar formulario, "cmdProxima", larguraUtil - 150, 104, 112, 33
    Campo formulario, "Tipo", 38, 146, larguraUtil - 770, "cbo"
    Campo formulario, "Inicio", larguraUtil - 716, 146, 158
    Campo formulario, "Fim", larguraUtil - 544, 146, 158
    Posicionar formulario, "cmdPesquisar", larguraUtil - 372, 170, 158, 36
    Posicionar formulario, "cmdExportar", larguraUtil - 200, 170, 162, 36
    Posicionar formulario, "lstResultado", 38, 222, larguraUtil - 76, y - 256
    Secao formulario, 1, 20, y, x - 36, 234
    Campo formulario, "Venda", 38, y + 44, 167
    Posicionar formulario, "cmdItens", 219, y + 68, x - 253, 36
    Posicionar formulario, "txtDetalhes", 38, y + 118, x - 72, 98
    Secao formulario, 2, x, y, larguraUtil - x - 20, 234
    Campo formulario, "Caixa", x + 18, y + 44, largura, "cbo"
    Campo formulario, "Motivo", x + 18, y + 110, largura
    Posicionar formulario, "cmdCancelarVenda", x + 18, y + 181, largura, 36
End Sub

Private Sub Cabecalho(ByVal formulario As Form, ByVal nome As String, ByVal lista As String)
    Set formulario.Controls(nome).Font = formulario.Controls(lista).Font
    formulario.Controls(nome).ForeColor = AZUL
End Sub

' Uniformiza textos para listas de largura fixa. A redução visual não altera os dados exportados.
Public Function Coluna(ByVal valor As String, ByVal largura As Long, Optional ByVal direita As Boolean = False) As String
    Dim espacos As String

    valor = Replace(Replace(Replace(valor, vbTab, " "), vbCr, " "), vbLf, " ")
    ' Preserva todos os dígitos monetários. O texto completo fica no registro e no CSV.
    If Len(valor) > largura And Not direita Then
        valor = Left$(valor, largura - 1) & "…"
    End If
    espacos = Space$(Maior(0, largura - Len(valor)))
    If direita Then
        Coluna = espacos & valor
    Else
        Coluna = valor & espacos
    End If
    Coluna = Coluna & "  "
End Function

' Uma inclusão sem código ainda não pode ser ativada ou inativada.
Public Sub ConfigurarSituacao(ByVal botao As CommandButton, ByVal rotuloEstado As Label, ByVal codigo As Long, ByVal ativo As Boolean)
    botao.Enabled = (codigo > 0)
    botao.Caption = IIf(ativo, "Inativar", "Ativar")
    rotuloEstado.ForeColor = IIf(ativo, RGB(12, 108, 76), RGB(154, 79, 0))
    If codigo = 0 Then
        rotuloEstado.ForeColor = TEXTO
    End If
End Sub

' Cria uma superfície de desenho independente para preservar o comportamento do botão nativo.
Private Sub CriarIcone(ByVal formulario As Form, ByVal nome As String)
    Dim icone As VB.PictureBox

    Set icone = formulario.Controls.Add("VB.PictureBox", nome)
    icone.BorderStyle = 0
    icone.TabStop = False
    icone.AutoRedraw = True
    icone.Font.Name = "Segoe MDL2 Assets"
    icone.Visible = (icone.Font.Name = "Segoe MDL2 Assets")
End Sub

' O desenho Unicode usa a API do Windows para exibir símbolos fora da página de código do VB6.
Private Sub DesenharIcone(ByVal formulario As Form, ByVal nome As String, ByVal x As Single, ByVal y As Single, ByVal glifo As Long, ByVal fundoIcone As Long, ByVal cor As Long)
    Dim icone As VB.PictureBox, simbolo As String

    Set icone = formulario.Controls(nome)
    icone.Move x * 15 * mEscala, y * 15 * mEscala, 24 * 15 * mEscala, 24 * 15 * mEscala
    icone.Font.Size = 14 * mEscala
    icone.BackColor = fundoIcone
    icone.ForeColor = cor
    icone.Cls
    simbolo = ChrW$(glifo)
    EscreverSimbolo icone.hDC, 1, 1, StrPtr(simbolo), 1
    icone.Refresh
End Sub

' Guarda o índice ativo em Tag para reposicionar o marcador quando a janela mudar de tamanho.
Public Sub DestacarMenu(ByVal formulario As Form, ByVal indice As Integer)
    Dim marcador As Label, referencia As VB.PictureBox

    Set marcador = formulario.Controls("uiAtivo")
    marcador.Visible = (indice >= 0)
    If indice < 0 Then
        Exit Sub
    End If
    Set referencia = formulario.Controls("uiIcone" & indice)
    marcador.Tag = CStr(indice)
    marcador.Move 0, referencia.Top, 60, referencia.Height
    marcador.ZOrder 0
    marcador.Refresh
End Sub
