VERSION 5.00
Begin VB.Form frmAcesso
   Icon = "frmAcesso.frx":0000
   Caption = "SEV - Acesso"
   ClientWidth = 5500
   ClientHeight = 6000
   ScaleWidth = 5500
   ScaleHeight = 6000
   StartUpPosition = 2
   BorderStyle = 2
   MaxButton = -1
   BeginProperty Font
      Name = "Tahoma"
      Size = 9
      Weight = 400
      Charset = 0
   EndProperty
   Begin VB.CheckBox chkMostrar
      Caption = "&Mostrar senha"
      Left = 0
      Top = 0
      Width = 2600
      Height = 375
      TabIndex = 5
   End
   Begin VB.Image uiLogo
      Picture = "frmAcesso.frx":3AFA
      Stretch = -1
      Left = 0
      Top = 0
      Width = 300
      Height = 300
   End
   Begin VB.Label lblNome
      Left = 400
      Top = 300
      Width = 4300
      Height = 300
      Caption = "Seu nome (primeiro acesso)"
   End
   Begin VB.TextBox txtNome
      Left = 400
      Top = 630
      Width = 4300
      Height = 390
      Text = ""
      MaxLength = 100
      TabIndex = 0
   End
   Begin VB.Label lblUsuario
      Left = 400
      Top = 1200
      Width = 4300
      Height = 300
      Caption = "Usuário"
   End
   Begin VB.TextBox txtUsuario
      Left = 400
      Top = 1530
      Width = 4300
      Height = 390
      Text = ""
      MaxLength = 50
      TabIndex = 1
   End
   Begin VB.Label lblSenha
      Left = 400
      Top = 2100
      Width = 4300
      Height = 300
      Caption = "Senha"
   End
   Begin VB.TextBox txtSenha
      Left = 400
      Top = 2430
      Width = 4300
      Height = 390
      Text = ""
      PasswordChar = "*"
      MaxLength = 128
      TabIndex = 2
   End
   Begin VB.Label lblConfirmacao
      Left = 400
      Top = 3000
      Width = 4300
      Height = 300
      Caption = "Confirme a senha (primeiro acesso)"
   End
   Begin VB.TextBox txtConfirmacao
      Left = 400
      Top = 3330
      Width = 4300
      Height = 390
      Text = ""
      PasswordChar = "*"
      MaxLength = 128
      TabIndex = 3
   End
   Begin VB.CommandButton cmdEntrar
      Left = 400
      Top = 4100
      Width = 1900
      Height = 480
      Caption = "Entrar"
      TabIndex = 4
   End
   Begin VB.Label lblAviso
      Left = 400
      Top = 4800
      Width = 4600
      Height = 900
      Caption = "No primeiro acesso, crie o administrador com uma senha de pelo menos 8 caracteres."
   End
End
Attribute VB_Name = "frmAcesso"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mVisualPronto As Boolean
Private mEstadoInicial As String

Private mPrimeiroAcesso As Boolean

' O banco indica se ainda é preciso criar o administrador. Somente nesse caso
' o formulário solicita o nome completo e a confirmação da senha.
Private Sub Form_Load()
    Dim registros As ADODB.Recordset

    On Error GoTo Falha

    PrepararVisual Me
    mVisualPronto = True
    OrganizarVisual Me
    Set registros = Consultar("dbo.usp_LoginPreparar", "@Usuario", "")
    Controls("uiEstado").Caption = "SEV 1.3  |  Conectado"
    mPrimeiroAcesso = CBool(registros.Fields("PrimeiroAcesso").Value)
    registros.Close
    txtNome.Enabled = mPrimeiroAcesso
    txtConfirmacao.Enabled = mPrimeiroAcesso
    txtNome.Visible = mPrimeiroAcesso
    lblNome.Visible = mPrimeiroAcesso
    txtConfirmacao.Visible = mPrimeiroAcesso
    lblConfirmacao.Visible = mPrimeiroAcesso
    OrganizarVisual Me
    If Not mPrimeiroAcesso Then
        Me.Height = 580 * 15
    End If
    If mPrimeiroAcesso Then
        cmdEntrar.Caption = "Criar administrador"
    Else
        lblAviso.Caption = "Entre com seu usuário e senha."
    End If
    mEstadoInicial = EstadoEdicao(Me)
    Exit Sub

Falha:
    Controls("uiEstado").Caption = "SEV 1.3  |  Conexão indisponível"
    ExibirErro Err.Description
End Sub

Private Sub chkMostrar_Click()
    txtSenha.PasswordChar = IIf(chkMostrar.Value = vbChecked, "", "*")
    txtConfirmacao.PasswordChar = txtSenha.PasswordChar
End Sub

' No primeiro acesso, cria a conta antes de seguir o mesmo fluxo de autenticação.
' A sessão só é preenchida após o servidor aceitar a prova derivada da senha.
Private Sub cmdEntrar_Click()
    Dim registros As ADODB.Recordset, valorAleatorio As String, prova As String

    On Error GoTo Falha

    If Len(Trim$(txtUsuario.Text)) = 0 Or Len(txtSenha.Text) = 0 Then
        Err.Raise vbObjectError + 1, , "Informe usuário e senha."
    End If
    cmdEntrar.Enabled = False
    If mPrimeiroAcesso Then
        If txtSenha.Text <> txtConfirmacao.Text Then
            Err.Raise vbObjectError + 2, , "As senhas não conferem."
        End If
        If Len(Trim$(txtNome.Text)) = 0 Then
            Err.Raise vbObjectError + 3, , "Informe seu nome."
        End If
        Set registros = Consultar("dbo.usp_PrimeiroAdministrador", _
            "@Nome", Trim$(txtNome.Text), _
            "@Usuario", Trim$(txtUsuario.Text), _
            "@Credencial", CriarCredencial(txtSenha.Text))
        registros.Close
        mPrimeiroAcesso = False
        txtNome.Enabled = False
        txtConfirmacao.Enabled = False
    End If
    ' A derivação local usa o valor aleatório da conta para reproduzir a prova esperada.
    Set registros = Consultar("dbo.usp_LoginSalt", "@Usuario", Trim$(txtUsuario.Text))
    valorAleatorio = CStr(registros.Fields("Salt").Value)
    registros.Close
    prova = DerivarSenha(txtSenha.Text, valorAleatorio)
    Set registros = Consultar("dbo.usp_AutenticarUsuario", "@Usuario", Trim$(txtUsuario.Text), "@Prova", prova)
    IdentificadorSessao = CStr(registros.Fields("Token").Value)
    UsuarioAtual = CLng(registros.Fields("UsuarioID").Value)
    PerfilAtual = CStr(registros.Fields("Perfil").Value)
    NomeUsuarioAtual = Trim$(txtUsuario.Text)
    registros.Close
    txtSenha.Text = ""
    txtConfirmacao.Text = ""
    prova = ""
    mEstadoInicial = EstadoEdicao(Me)
    frmPrincipal.Show
    Unload Me
    Exit Sub

Falha:
    cmdEntrar.Enabled = True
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
