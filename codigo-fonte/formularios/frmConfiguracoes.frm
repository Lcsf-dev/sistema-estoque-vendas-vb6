VERSION 5.00
Begin VB.Form frmConfiguracoes
   Icon = "frmConfiguracoes.frx":0000
   Caption = "SEV - Configurações e backup"
   ClientWidth = 9300
   ClientHeight = 7200
   ScaleWidth = 9300
   ScaleHeight = 7200
   StartUpPosition = 2
   BorderStyle = 2
   MaxButton = -1
   BeginProperty Font
      Name = "Tahoma"
      Size = 9
      Weight = 400
      Charset = 0
   EndProperty
   Begin VB.Label lblNome
      Left = 300
      Top = 300
      Width = 8200
      Height = 300
      Caption = "Nome do estabelecimento"
   End
   Begin VB.TextBox txtNome
      Left = 300
      Top = 630
      Width = 8200
      Height = 390
      Text = ""
      MaxLength = 150
      TabIndex = 0
   End
   Begin VB.CheckBox chkNegativo
      Left = 300
      Top = 1250
      Width = 8000
      Height = 400
      Caption = "Permitir estoque negativo (exceção operacional)"
      TabIndex = 1
   End
   Begin VB.Label lblAdministrador
      Left = 300
      Top = 2000
      Width = 4300
      Height = 300
      Caption = "Desconto máximo do Administrador (%)"
   End
   Begin VB.TextBox txtAdministrador
      Left = 300
      Top = 2330
      Width = 4300
      Height = 390
      Text = ""
      MaxLength = 150
      TabIndex = 2
   End
   Begin VB.Label lblGerente
      Left = 300
      Top = 2900
      Width = 4300
      Height = 300
      Caption = "Desconto máximo do Gerente (%)"
   End
   Begin VB.TextBox txtGerente
      Left = 300
      Top = 3230
      Width = 4300
      Height = 390
      Text = ""
      MaxLength = 150
      TabIndex = 3
   End
   Begin VB.Label lblVendedor
      Left = 300
      Top = 3800
      Width = 4300
      Height = 300
      Caption = "Desconto máximo do Vendedor (%)"
   End
   Begin VB.TextBox txtVendedor
      Left = 300
      Top = 4130
      Width = 4300
      Height = 390
      Text = ""
      MaxLength = 150
      TabIndex = 4
   End
   Begin VB.CommandButton cmdSalvar
      Left = 300
      Top = 4800
      Width = 3000
      Height = 480
      Caption = "Salvar configurações"
      TabIndex = 5
   End
   Begin VB.CommandButton cmdCopiaSeguranca
      Left = 3800
      Top = 4800
      Width = 3800
      Height = 480
      Caption = "Criar e verificar backup"
      TabIndex = 6
   End
   Begin VB.Label lblCopiaSeguranca
      Left = 300
      Top = 5500
      Width = 8300
      Height = 1200
      Caption = "O backup será salvo na pasta padrão da instância SQL Server. A restauração é feita com o aplicativo fechado pelo procedimento documentado."
   End
End
Attribute VB_Name = "frmConfiguracoes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mVisualPronto As Boolean
Private mEstadoInicial As String

' Associa os limites pelo nome do perfil, independentemente da ordem de retorno.
' O diagnóstico informa a última cópia verificada pelo aplicativo.
Private Sub Form_Load()
    Dim registros As ADODB.Recordset

    On Error GoTo Falha

    PrepararVisual Me
    mVisualPronto = True
    OrganizarVisual Me
    Set registros = Consultar("dbo.usp_ConfiguracoesObter")
    txtNome.Text = Texto(registros.Fields("NomeEstabelecimento").Value)
    chkNegativo.Value = IIf(registros.Fields("PermitirEstoqueNegativo").Value, 1, 0)
    registros.Close
    Set registros = Consultar("dbo.usp_PerfisListar")
    Do Until registros.EOF
        Select Case Texto(registros.Fields("Nome").Value)
            Case "Administrador"
                txtAdministrador.Text = Texto(registros.Fields("PercentualMaximoDesconto").Value)
            Case "Gerente"
                txtGerente.Text = Texto(registros.Fields("PercentualMaximoDesconto").Value)
            Case "Vendedor"
                txtVendedor.Text = Texto(registros.Fields("PercentualMaximoDesconto").Value)
        End Select
        registros.MoveNext
    Loop
    registros.Close
    Set registros = Consultar("dbo.usp_Diagnostico")
    lblCopiaSeguranca.Caption = "Sem backup verificado registrado pelo aplicativo."
    If Not IsNull(registros.Fields("UltimoBackup").Value) Then
        lblCopiaSeguranca.Caption = "Último backup verificado pelo aplicativo em " & Format$(registros.Fields("UltimoBackup").Value, "dd/mm/yyyy hh:nn:ss")
    End If
    registros.Close
    mEstadoInicial = EstadoEdicao(Me)
    Exit Sub

Falha:
    ExibirErro Err.Description
End Sub

' Envia a política de estoque e os limites de desconto juntos para evitar aplicação parcial.
Private Sub cmdSalvar_Click()
    Dim registros As ADODB.Recordset

    On Error GoTo Falha

    Set registros = Consultar("dbo.usp_ConfiguracoesSalvar", _
        "@Nome", Trim$(txtNome.Text), _
        "@PermitirNegativo", CBool(chkNegativo.Value), _
        "@LimiteAdministrador", Dinheiro(txtAdministrador.Text), _
        "@LimiteGerente", Dinheiro(txtGerente.Text), _
        "@LimiteVendedor", Dinheiro(txtVendedor.Text))
    mEstadoInicial = EstadoEdicao(Me)
    registros.Close
    MsgBox "Configurações salvas.", vbInformation
    Exit Sub

Falha:
    ExibirErro Err.Description
End Sub

' A cópia é criada pelo serviço SQL Server. O caminho retornado pertence ao servidor
' e só deve ser apresentado como verificado depois do término do comando.
Private Sub cmdCopiaSeguranca_Click()
    Dim arquivo As String

    On Error GoTo Falha

    cmdCopiaSeguranca.Enabled = False

    arquivo = CriarCopiaSeguranca()
    lblCopiaSeguranca.Caption = "Backup verificado em " & Format$(Now, "dd/mm/yyyy hh:nn") & vbCrLf & arquivo
    cmdCopiaSeguranca.Enabled = True
    MsgBox lblCopiaSeguranca.Caption, vbInformation, "SEV - Confirmação"
    Exit Sub

Falha:
    cmdCopiaSeguranca.Enabled = True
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
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If Not mVisualPronto Then
        Exit Sub
    End If
    If Not PodeDescartar(Me, mEstadoInicial) Then
        Cancel = 1
    End If
End Sub
