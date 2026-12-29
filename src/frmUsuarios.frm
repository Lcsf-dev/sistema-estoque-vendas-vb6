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
Private mInicial As String
Private mRestaurando As Boolean

Private mCodigo As Long
Private mUsuarios As ADODB.Recordset
Private Sub Form_Load()
    On Error GoTo Falha
    PrepararVisual Me
    mVisualPronto = True
    OrganizarVisual Me
    Set mPerfis = Consultar("dbo.usp_PerfisListar")
    PopularLista cboPerfil, mPerfis.Clone, "PerfilID", "Nome"
    Atualizar
    mInicial = EstadoEdicao(Me)
    Exit Sub
Falha: ExibirErro Err.Description
End Sub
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
Private Sub lstUsuarios_Click()
    On Error GoTo Falha
    Dim anterior As Long
    If mRestaurando Or lstUsuarios.ListIndex < 0 Then Exit Sub
    If Not PodeDescartar(Me, mInicial) Then
        mRestaurando = True
        lstUsuarios.ListIndex = -1
        For anterior = 0 To lstUsuarios.ListCount - 1
            If lstUsuarios.ItemData(anterior) = mCodigo Then lstUsuarios.ListIndex = anterior: Exit For
        Next anterior
        mRestaurando = False
        Exit Sub
    End If
    mUsuarios.MoveFirst
    Do Until mUsuarios.EOF
        If CLng(mUsuarios.Fields("UsuarioID").Value) = lstUsuarios.ItemData(lstUsuarios.ListIndex) Then Exit Do
        mUsuarios.MoveNext
    Loop
    If mUsuarios.EOF Then Exit Sub
    mCodigo = CLng(mUsuarios.Fields("UsuarioID").Value)
    txtNome.Text = Texto(mUsuarios.Fields("Nome").Value): txtUsuario.Text = Texto(mUsuarios.Fields("Usuario").Value)
    SelecionarOpcao cboPerfil, mUsuarios.Fields("PerfilID").Value
    chkAtivo.Value = IIf(mUsuarios.Fields("Ativo").Value, 1, 0)
    txtSenha.Text = "": txtConfirmacao.Text = ""
    mInicial = EstadoEdicao(Me)
    Exit Sub
Falha: ExibirErro Err.Description
End Sub
Private Sub cmdNovo_Click()
    If Not PodeDescartar(Me, mInicial) Then Exit Sub
    lstUsuarios.ListIndex = -1
    txtSenha.PasswordChar = "*"
    mCodigo = 0: txtNome.Text = "": txtUsuario.Text = "": txtSenha.Text = "": txtConfirmacao.Text = "": chkAtivo.Value = 1
    mInicial = EstadoEdicao(Me)
End Sub
Private Sub cmdSalvar_Click()
    Dim credencial As Variant, rs As ADODB.Recordset
    On Error GoTo Falha
    credencial = Null
    If Len(txtSenha.Text) > 0 Then
        If txtSenha.Text <> txtConfirmacao.Text Then Err.Raise vbObjectError + 1, , "As senhas não conferem."
        credencial = CriarCredencial(txtSenha.Text)
    ElseIf mCodigo = 0 Then
        Err.Raise vbObjectError + 2, , "Informe uma senha para o novo usuário."
    End If
    Set rs = Consultar("dbo.usp_UsuariosSalvar", "@ID", mCodigo, "@Nome", Trim$(txtNome.Text), "@Usuario", Trim$(txtUsuario.Text), "@PerfilID", CodigoLista(cboPerfil), "@Ativo", CBool(chkAtivo.Value), "@Credencial", credencial)
    rs.Close: mInicial = EstadoEdicao(Me): cmdNovo_Click: Atualizar
    MsgBox "Usuário salvo.", vbInformation, "SEV - Confirmação"
    Exit Sub
Falha: ExibirErro Err.Description
End Sub


Private Sub Form_Resize()
    If mVisualPronto And Me.WindowState <> vbMinimized Then OrganizarVisual Me
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyEscape And Shift = 0 Then KeyCode = 0: Unload Me: Exit Sub
    If Shift <> 0 Then Exit Sub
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
    If Not mVisualPronto Then Exit Sub
    If Not PodeDescartar(Me, mInicial) Then Cancel = 1
End Sub

Private Sub cboPerfil_Click()
    If cboPerfil.ListIndex < 0 Then Exit Sub
    If mPerfis Is Nothing Then Exit Sub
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
