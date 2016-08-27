VERSION 5.00
Begin VB.Form frmChat 
   ClientHeight    =   7965
   ClientLeft      =   210
   ClientTop       =   345
   ClientWidth     =   8805
   Icon            =   "frmChat.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   7965
   ScaleWidth      =   8805
   WindowState     =   2  'Maximized
   Begin VB.Timer Timer2 
      Interval        =   100
      Left            =   120
      Top             =   6960
   End
   Begin VB.CommandButton cmdSair 
      Caption         =   "&SAIR"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   525
      Left            =   4665
      TabIndex        =   7
      Top             =   7245
      Width           =   4005
   End
   Begin VB.Timer Timer1 
      Interval        =   100
      Left            =   120
      Top             =   6480
   End
   Begin VB.CommandButton cmdEnviar 
      BackColor       =   &H00000000&
      Caption         =   "&ENVIAR"
      Default         =   -1  'True
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   525
      Left            =   90
      TabIndex        =   6
      Top             =   7245
      Width           =   4500
   End
   Begin VB.TextBox txtMensagem 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   5190
      TabIndex        =   5
      Top             =   6870
      Width           =   3480
   End
   Begin VB.ComboBox cboUsers 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   2400
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   6855
      Width           =   2655
   End
   Begin VB.ComboBox cboAção 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   90
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   6855
      Width           =   2175
   End
   Begin VB.TextBox txtTextos 
      BackColor       =   &H00400000&
      BeginProperty Font 
         Name            =   "System"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   6375
      Left            =   0
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   0
      Top             =   0
      Width           =   11775
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Fala:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   210
      Left            =   5235
      TabIndex        =   4
      Top             =   6660
      Width           =   345
   End
   Begin VB.Label lblApelido 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Apelido"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Left            =   90
      TabIndex        =   1
      Top             =   6555
      Width           =   795
   End
End
Attribute VB_Name = "frmChat"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Type NOTIFYICONDATA
    cbSize As Long
    hWnd As Long
    uId As Long
    uFlags As Long
    uCallBackMessage As Long
    hIcon As Long
    szTip As String * 64
End Type
Private Const NIM_ADD = &H0
Private Const NIM_MODIFY = &H1
Private Const NIM_DELETE = &H2
Private Const WM_MOUSEMOVE = &H200
Private Const NIF_MESSAGE = &H1
Private Const NIF_ICON = &H2
Private Const NIF_TIP = &H4
Private Const WM_LBUTTONDBLCLK = &H203
Private Const WM_LBUTTONDOWN = &H201
Private Const WM_LBUTTONUP = &H202
Private Const WM_RBUTTONDBLCLK = &H206
Private Const WM_RBUTTONDOWN = &H204
Private Const WM_RBUTTONUP = &H205
Private Declare Function Shell_NotifyIcon Lib "shell32" Alias "Shell_NotifyIconA" (ByVal dwMessage As Long, pnid As NOTIFYICONDATA) As Boolean
Dim nid As NOTIFYICONDATA

Dim TamArqOld As Long
Dim TamArqNew As Long

Private Sub cboAção_Click()
    Select Case cboAção.Text
        Case "Palavrão"
            txtMensagem.Visible = False
        Case "Sorrir"
            txtMensagem.Visible = False
        Case "Dar fora"
            txtMensagem.Visible = False
        Case "Flertar"
            txtMensagem.Visible = False
        Case Else
            txtMensagem.Visible = True
    End Select
End Sub

Private Sub cmdEnviar_Click()
    If Me.txtMensagem.Visible Then
        If Len(Trim(txtMensagem)) = 0 Then Exit Sub
        Mensagem strApelido, cboUsers.List(cboUsers.ListIndex), cboAção.List(cboAção.ListIndex), txtMensagem.Text
        txtMensagem.Text = ""
        txtMensagem.SetFocus
    Else
        Mensagem strApelido, cboUsers.List(cboUsers.ListIndex), cboAção.List(cboAção.ListIndex), ""
    End If
End Sub

Private Sub cmdSair_Click()
    Sai
    End
End Sub

Private Sub Form_Activate()
    Screen.MousePointer = 0
    txtMensagem.SetFocus
End Sub

Private Sub Form_Load()
    With cboAção
        .AddItem "Dialogar com"
        .AddItem "Palavrão"
        .AddItem "Concordar"
        .AddItem "Discordar"
        .AddItem "Perguntar"
        .AddItem "Surpreender-se"
        .AddItem "Murmurar"
        .AddItem "Sorrir"
        .AddItem "Desculpar-se"
        .AddItem "Entusiasmar-se"
        .AddItem "Menosprezar"
        .AddItem "Dar fora"
        .AddItem "Suspirar"
        .AddItem "Flertar"
        .AddItem "Reponder"
        .AddItem "Brigar"
        .AddItem "Gritar"
        .AddItem "Xingar"
        .AddItem "PRIVADO"
    End With
    Me.Caption = strSala
    lblApelido.Caption = strApelido
    cboAção.ListIndex = 0
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    On Error Resume Next
    Dim msg As Long
    Dim sFilter As String
    msg = X / Screen.TwipsPerPixelX
    Select Case msg
    Case WM_LBUTTONDBLCLK
        Shell_NotifyIcon NIM_DELETE, nid
        Timer2.Interval = 100
        Me.Show
        Me.WindowState = vbMaximized
    End Select
End Sub

Private Sub Form_Resize()
    txtTextos.Width = ScaleWidth
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Call Sai
End Sub

Private Sub Timer1_Timer()
    On Error GoTo Erro
    Dim filenum As Integer
    Dim i As Integer
    filenum = FreeFile
    TamArqNew = FileLen(strServerPath & strSala & "\" & strApelido)
    If TamArqNew <> TamArqOld Then
        TamArqOld = TamArqNew
        Open strServerPath & strSala & "\" & strApelido For Input As #filenum
            txtTextos.Text = Input(LOF(filenum), filenum)
            txtTextos.SelStart = Len(txtTextos)
            ListaUsuários cboUsers.ListIndex
        Close #filenum
    End If
SaiSub:
    Exit Sub
Erro:
    MsgBox "Não foi possível a conexão, deve haver problemas na rede.", vbCritical, "Marcius - Bate Papo"
    Resume SaiSub
End Sub

Sub ListaUsuários(PosAnt As Integer)
    On Error GoTo Erro
    Dim Arquivo As String
    Svr = strServerPath & strSala
    If Right(Svr, 1) <> "\" Then Svr = Svr & "\"
    Arquivo = Dir(Svr & "*.*")
    cboUsers.Clear
    cboUsers.AddItem "Todos os visitantes"
    Do Until Arquivo = ""
        cboUsers.AddItem Arquivo
        Arquivo = Dir()
    Loop
    If PosAnt = -1 Then PosAnt = 0
    cboUsers.ListIndex = PosAnt
SaiSub:
    Exit Sub
Erro:
    MsgBox "Não foi possível a conexão, deve haver problemas na rede.", vbCritical, "Marcius - Bate Papo"
    Resume SaiSub
End Sub

Sub Mensagem(De As String, Para As String, Ação As String, Mensagem As String)
    On Error GoTo Erro
    Dim Svr As String
    Dim Arquivo As String
    Svr = strServerPath & strSala
    If Right(Svr, 1) <> "\" Then Svr = Svr & "\"
    If Ação = "PRIVADO" And Para <> "Todos os visitantes" Then
        Open Svr & Para For Append As #1
            Print #1, Time & " " & PASSA & " " & De & "  apenas com " & Para & " " & PASSA & " " & Mensagem
            Print #1, ""
        Close #1
        Open Svr & De For Append As #1
            Print #1, Time & " " & PASSA & " " & De & "  apenas com " & Para & " " & PASSA & " " & Mensagem
            Print #1, ""
        Close #1
    Else
        Arquivo = Dir(Svr & "*.*")
        Do Until Arquivo = ""
            Open Svr & Arquivo For Append As #1
                If Ação = "Dialogar com" And Para = "Todos os visitantes" Then
                    Print #1, Time & " " & PASSA & " " & De & " " & PASSA & " " & Mensagem
                Else
                    Select Case Ação
                        Case "Dialogar com"
                            Print #1, Time & " " & PASSA & " " & De & " com " & Para & " " & PASSA & " " & Mensagem
                        Case "Palavrão"
                            Print #1, Time & " " & PASSA & " " & De & " com " & Para & " " & PASSA & " #$@!@##$!!...!!!"
                        Case "Concordar"
                            Print #1, Time & " " & PASSA & " " & De & " concordando com " & Para & " " & PASSA & " " & Mensagem
                        Case "Discordar"
                            Print #1, Time & " " & PASSA & " " & De & " discordando de " & Para & " " & PASSA & " " & Mensagem
                        Case "Perguntar"
                            Print #1, Time & " " & PASSA & " " & De & " com " & Para & " " & PASSA & " " & IIf(Right(Trim(Mensagem), 1) <> "?", Mensagem & " ?", Mensagem)
                        Case "Surpreender-se"
                            Print #1, Time & " " & PASSA & " " & De & " com " & Para & " " & PASSA & " " & IIf(Right(Trim(Mensagem), 3) <> "!!!", Mensagem & " !!!", Mensagem)
                        Case "Murmurar"
                            Print #1, Time & " " & PASSA & " " & De & " murmurando com " & Para & " " & PASSA & " ~~~~ " & Mensagem & " ~~~~"
                        Case "Sorrir"
                            Print #1, Time & " " & PASSA & " " & De & " com " & Para & " " & PASSA & " Ha!Ha!Ha!Ha! ..."
                        Case "Desculpar-se"
                            Print #1, Time & " " & PASSA & " " & De & " desculpando-se de " & Para & " " & PASSA & " " & Mensagem
                        Case "Entusiasmar-se"
                            Print #1, Time & " " & PASSA & " " & De & " entusiamado com " & Para & " " & PASSA & " " & Mensagem
                        Case "Menosprezar"
                            Print #1, Time & " " & PASSA & " " & De & " com " & Para & " " & PASSA & " Iuuuu!, " & Mensagem
                        Case "Dar fora"
                            Print #1, Time & " " & PASSA & " " & De & " com " & Para & " " & PASSA & " E pára por aqui!"
                        Case "Suspirar"
                            Print #1, Time & " " & PASSA & " " & De & " com " & Para & " " & PASSA & " Ufa!!!, " & Mensagem
                        Case "Flertar"
                            Print #1, Time & " " & PASSA & " " & De & " com " & Para & " " & PASSA & " @!"
                        Case "Reponder"
                            Print #1, Time & " " & PASSA & " " & De & " respondendo a " & Para & " " & PASSA & " " & Mensagem
                        Case "Brigar"
                            Print #1, Time & " " & PASSA & " " & De & " brigando com " & Para & " " & PASSA & " " & Mensagem & "!!!"
                        Case "Gritar"
                            Print #1, Time & " " & PASSA & " " & De & " com " & Para & " " & PASSA & " !!!" & Mensagem & "!!!"
                        Case "Xingar"
                            Print #1, Time & " " & PASSA & " " & De & " com " & Para & " " & PASSA & " #@!@#~~, " & Mensagem
                    End Select
                End If
                Print #1, ""
            Close #1
            Arquivo = Dir
        Loop
    End If
SaiSub:
    Exit Sub
Erro:
    MsgBox "Não foi possível a conexão, deve haver problemas na rede.", vbCritical, "Marcius - Bate Papo"
    Resume SaiSub
End Sub

Sub Sai()
    On Error GoTo Erro
    Mensagem strApelido, "Todos os visitantes", "Dialogar com", "Desistiu do papo ..."
    Kill strServerPath & strSala & "\" & strApelido & "."
SaiSub:
    Exit Sub
Erro:
    MsgBox "Não foi possível a conexão, deve haver problemas na rede.", vbCritical, "Marcius - Bate Papo"
    Resume SaiSub
End Sub

Private Sub Timer2_Timer()
    If Me.WindowState = vbMinimized Then
        Timer2.Interval = 0
        Me.Hide
        nid.cbSize = Len(nid)
        nid.hWnd = Me.hWnd
        nid.uId = vbNull
        nid.uFlags = NIF_ICON Or NIF_TIP Or NIF_MESSAGE
        nid.uCallBackMessage = WM_MOUSEMOVE
        nid.hIcon = Me.Icon
        nid.szTip = "Executa o Marcius - Bate Papo"
        Shell_NotifyIcon NIM_ADD, nid
    End If
End Sub

