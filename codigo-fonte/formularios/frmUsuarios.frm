VERSION 5.00
Begin VB.Form frmUsuarios
   Icon = "frmUsuarios.frx":0000
   Caption = "SEV - Usuários e permissões"
   ClientWidth = 9900
   ClientHeight = 6800
   ScaleWidth = 9900
   ScaleHeight = 6800
   StartUpPosition = 2
   BorderStyle = 2
   MaxButton = -1
   BeginProperty Font
      Name = "Tahoma"
      Size = 9
      Weight = 400
      Charset = 0
   EndProperty
   Begin VB.ListBox lstUsuarios
      IntegralHeight = 0
      Left = 300
      Top = 300
      Width = 4200
      Height = 6000

      TabIndex = 0
   End
   Begin VB.Label lblNome
      Left = 5000
      Top = 300
      Width = 4300
      Height = 300
      Caption = "Nome"
   End
   Begin VB.TextBox txtNome
      Left = 5000
      Top = 630
      Width = 4300
      Height = 390
      Text = ""
      MaxLength = 100
      TabIndex = 1
   End
   Begin VB.Label lblUsuario
      Left = 5000
      Top = 1200
      Width = 4300
      Height = 300
      Caption = "Usuário de acesso"
   End
   Begin VB.TextBox txtUsuario
      Left = 5000
      Top = 1530
      Width = 4300
      Height = 390
      Text = ""
      MaxLength = 50
      TabIndex = 2
   End
   Begin VB.Label lblPerfil
      Left = 5000
      Top = 2100
      Width = 4300
      Height = 300
      Caption = "Perfil"
   End
   Begin VB.ComboBox cboPerfil
      Left = 5000
      Top = 2430
      Width = 4300
      Height = 360
      Style = 2
      TabIndex = 3
   End
   Begin VB.Label lblSenha
      Left = 5000
      Top = 3000
      Width = 4300
      Height = 300
      Caption = "Nova senha (mín. 8; vazia mantém)"
   End
   Begin VB.TextBox txtSenha
      Left = 5000
      Top = 3330
      Width = 4300
      Height = 390
      Text = ""
      PasswordChar = "*"
      MaxLength = 128
      TabIndex = 4
   End
   Begin VB.Label lblConfirmacao
      Left = 5000
      Top = 3900
      Width = 4300
      Height = 300
      Caption = "Confirme a nova senha"
   End
   Begin VB.TextBox txtConfirmacao
      Left = 5000
      Top = 4230
      Width = 4300
      Height = 390
      Text = ""
      PasswordChar = "*"
      MaxLength = 128
      TabIndex = 5
   End
   Begin VB.CheckBox chkAtivo
      Left = 5000
      Top = 4850
      Width = 4300
      Height = 400
      Caption = "Usuário ativo"
      Value = 1
      TabIndex = 6
   End
   Begin VB.CommandButton cmdSalvar
      Left = 5000
      Top = 5550
      Width = 1900
      Height = 480
      Caption = "Salvar usuário"
      TabIndex = 7
   End
   Begin VB.CommandButton cmdNovo
      Left = 7300
      Top = 5550
      Width = 1900
      Height = 480
      Caption = "Novo"
      TabIndex = 8
   End
End
Attribute VB_Name = "frmUsuarios"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mVisualPronto As Boolean
Private mPerfis As ADODB.Recordset
Private mEstadoInicial As String
Private mRestaurandoSelecao As Boolean

Private mCodigoRegistro As Long
Private mUsuarios As ADODB.Recordset

Private Sub Form_Load()
    On Error GoTo Falha

    PrepararVisual Me
    mVisualPronto = True
    OrganizarVisual Me
    Set mPerfis = Consultar("dbo.usp_PerfisListar")
    PopularLista cboPerfil, mPerfis.Clone, "PerfilID", "Nome"
    Atualizar
    mEstadoInicial = EstadoEdicao(Me)
    Exit Sub

Falha:
    ExibirErro Err.Description
End Sub

' Mantém os dados dos usuários em memória e vincula cada linha ao código, não ao nome exibido.
Private Sub Atualizar()
    Set mUsuarios = Consultar("dbo.usp_UsuariosListar")
    lstUsuarios.Clear
    Controls("uiCabUsuarios").Caption = Coluna("Nome", 16) & Coluna("Usuário", 12) & Coluna("Perfil", 13) & "Estado"
    Do Until mUsuarios.EOF
        lstUsuarios.AddItem Coluna(Texto(mUsuarios.Fields("Nome").Value), 16) & Coluna(Texto(mUsuarios.Fields("Usuario").Value), 12) & Coluna(Texto(mUsuarios.Fields("Perfil").Value), 13) & IIf(mUsuarios.Fields("Ativo").Value, "Ativo", "Inativo")
        lstUsuarios.ItemData(lstUsuarios.NewIndex) = CLng(mUsuarios.Fields("UsuarioID").Value)
        mUsuarios.MoveNext
    Loop
    AtualizarRolagem Me
End Sub

' Recupera o usuário pelo código e deixa os campos de senha vazios durante a edição.
Private Sub lstUsuarios_Click()
    On Error GoTo Falha

    If mRestaurandoSelecao Or lstUsuarios.ListIndex < 0 Then
        Exit Sub
    End If
    If Not PodeDescartar(Me, mEstadoInicial) Then
        RestaurarSelecao lstUsuarios, mCodigoRegistro, mRestaurandoSelecao
        Exit Sub
    End If
    mUsuarios.MoveFirst
    Do Until mUsuarios.EOF
        If CLng(mUsuarios.Fields("UsuarioID").Value) = lstUsuarios.ItemData(lstUsuarios.ListIndex) Then
            Exit Do
        End If
        mUsuarios.MoveNext
    Loop
    If mUsuarios.EOF Then
        Exit Sub
    End If
    mCodigoRegistro = CLng(mUsuarios.Fields("UsuarioID").Value)
    txtNome.Text = Texto(mUsuarios.Fields("Nome").Value)
    txtUsuario.Text = Texto(mUsuarios.Fields("Usuario").Value)
    SelecionarOpcao cboPerfil, mUsuarios.Fields("PerfilID").Value
    chkAtivo.Value = IIf(mUsuarios.Fields("Ativo").Value, 1, 0)
    txtSenha.Text = ""
    txtConfirmacao.Text = ""
    mEstadoInicial = EstadoEdicao(Me)
    Exit Sub

Falha:
    ExibirErro Err.Description
End Sub

' Só abandona uma edição após verificar se o operador aceita descartar as alterações.
Private Sub cmdNovo_Click()
    If Not PodeDescartar(Me, mEstadoInicial) Then
        Exit Sub
    End If
    lstUsuarios.ListIndex = -1
    txtSenha.PasswordChar = "*"
    mCodigoRegistro = 0
    txtNome.Text = ""
    txtUsuario.Text = ""
    txtSenha.Text = ""
    txtConfirmacao.Text = ""
    chkAtivo.Value = 1
    mEstadoInicial = EstadoEdicao(Me)
End Sub

' Uma nova conta exige senha. Na edição, a credencial nula preserva a senha atual.
' Quando há troca, as duas entradas precisam coincidir antes da derivação.
Private Sub cmdSalvar_Click()
    Dim credencial As Variant, registros As ADODB.Recordset

    On Error GoTo Falha

    credencial = Null
    If Len(txtSenha.Text) > 0 Then
        If txtSenha.Text <> txtConfirmacao.Text Then
            Err.Raise vbObjectError + 1, , "As senhas não conferem."
        End If
        credencial = CriarCredencial(txtSenha.Text)
    ElseIf mCodigoRegistro = 0 Then
        Err.Raise vbObjectError + 2, , "Informe uma senha para o novo usuário."
    End If
    Set registros = Consultar("dbo.usp_UsuariosSalvar", _
        "@ID", mCodigoRegistro, _
        "@Nome", Trim$(txtNome.Text), _
        "@Usuario", Trim$(txtUsuario.Text), _
        "@PerfilID", CodigoLista(cboPerfil), _
        "@Ativo", CBool(chkAtivo.Value), _
        "@Credencial", credencial)
    registros.Close
    mEstadoInicial = EstadoEdicao(Me)
    cmdNovo_Click
    Atualizar
    MsgBox "Usuário salvo.", vbInformation, "SEV - Confirmação"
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
    If Shift <> 0 Then
        Exit Sub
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

' Exibe as permissões do perfil selecionado para conferência antes de salvar a conta.
Private Sub cboPerfil_Click()
    If cboPerfil.ListIndex < 0 Then
        Exit Sub
    End If
    If mPerfis Is Nothing Then
        Exit Sub
    End If
    mPerfis.MoveFirst
    Do Until mPerfis.EOF
        If mPerfis.Fields("PerfilID").Value = CodigoLista(cboPerfil) Then
            Controls("uiPerfis").Caption = "Ajustar estoque: " & IIf(mPerfis.Fields("PodeAjustarEstoque").Value, "sim", "não") & _
                "   /   Cancelar venda: " & IIf(mPerfis.Fields("PodeCancelarVenda").Value, "sim", "não") & vbCrLf & _
                "Desconto máximo: " & Format$(mPerfis.Fields("PercentualMaximoDesconto").Value, "0.00") & "%"
            Exit Do
        End If
        mPerfis.MoveNext
    Loop
End Sub
