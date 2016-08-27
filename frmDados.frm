VERSION 5.00
Begin VB.Form frmDados 
   BackColor       =   &H00000000&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Marcius - Bate Papo"
   ClientHeight    =   5145
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5790
   Icon            =   "frmDados.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   5145
   ScaleWidth      =   5790
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdSobre 
      Caption         =   "&Créditos"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   60
      TabIndex        =   11
      Top             =   3915
      Width           =   2460
   End
   Begin VB.CommandButton cmdAtualiza 
      Caption         =   "&Relistar salas"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   45
      TabIndex        =   8
      Top             =   3300
      Width           =   2460
   End
   Begin VB.CommandButton cmdNovaSala 
      Caption         =   "&Criar uma nova sala"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   45
      TabIndex        =   7
      Top             =   2865
      Width           =   2445
   End
   Begin VB.CommandButton cmdSair 
      Caption         =   "Sai&r"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2925
      TabIndex        =   6
      Top             =   4470
      Width           =   2805
   End
   Begin VB.CommandButton cmdEntrar 
      Caption         =   "&Entrar na sala"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   75
      TabIndex        =   5
      Top             =   4470
      Width           =   2805
   End
   Begin VB.TextBox txtApelido 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   30
      MaxLength       =   20
      TabIndex        =   4
      Top             =   2445
      Width           =   2460
   End
   Begin VB.ListBox lstSalas 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   1950
      Left            =   2625
      Sorted          =   -1  'True
      TabIndex        =   1
      Top             =   2370
      Width           =   3090
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Digite seu NICK e selecione sua sala"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   240
      Left            =   15
      TabIndex        =   10
      Top             =   1755
      Width           =   5670
   End
   Begin VB.Image Image1 
      Height          =   1695
      Left            =   -15
      Picture         =   "frmDados.frx":030A
      Top             =   0
      Width           =   5745
   End
   Begin VB.Label lblQuant 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   210
      Left            =   75
      TabIndex        =   9
      Top             =   4890
      Width           =   45
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Nick:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   210
      Left            =   60
      TabIndex        =   3
      Top             =   2205
      Width           =   390
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Digite seu NICK e selecione sua sala"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   240
      Left            =   30
      TabIndex        =   2
      Top             =   1785
      Width           =   5670
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Salas:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   210
      Left            =   2685
      TabIndex        =   0
      Top             =   2145
      Width           =   480
   End
End
Attribute VB_Name = "frmDados"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmdAtualiza_Click()
    Form_Load
End Sub

Private Sub cmdEntrar_Click()
    On Error GoTo Erro
    Dim Arquivo As String
    Dim Svr As String
    If lstSalas.ListIndex = -1 Then
        MsgBox "Selecione uma sala", 64, "Marcius - Bate Papo"
        Exit Sub
    End If
    If NumeroDeUsuarios(lstSalas.List(lstSalas.ListIndex)) >= 50 Then
        MsgBox "O programa só aceita 50 usuários por sala. Teste outra sala.", 64, "Marcius - Bate Papo"
        Exit Sub
    End If
    Screen.MousePointer = 11
    strSala = lstSalas.List(lstSalas.ListIndex)
    strApelido = Trim(txtApelido)
    Svr = strServerPath & strSala
    If Right(Svr, 1) <> "\" Then Svr = Svr & "\"
    If Dir(Svr & txtApelido) <> "" Then
        MsgBox "Nesta sala já existe um usuário com este nick.", 64
        Screen.MousePointer = 0
        Exit Sub
    End If
    Open Svr & strApelido For Output As #1
    Close #1
    Arquivo = Dir(Svr & "*.*")
    Do Until Arquivo = ""
        Open Svr & Arquivo For Append As #1
            Print #1, Time & " " & PASSA & " " & strApelido & " " & PASSA & " Está entrando na sala..."
            Print #1, ""
        Close #1
        Arquivo = Dir()
    Loop
    Unload Me
    frmChat.Show 1
SaiSub:
    Exit Sub
Erro:
    MsgBox "Não foi possível a conexão, deve haver problemas na rede.", vbCritical, "Marcius - Bate Papo"
    Resume SaiSub
End Sub

Private Sub cmdNovaSala_Click()
    On Error GoTo Erro
    Dim NomeSala As String
    NomeSala = InputBox("Nome da nova sala:", "Marcius - Bate Papo")
    If Len(Trim(NomeSala)) > 0 Then
        MkDir strServerPath & NomeSala
        lstSalas.AddItem NomeSala
    End If
SaiSub:
    Exit Sub
Erro:
    MsgBox "Não foi possível criar a sala:" & vbCrLf & vbCrLf & _
        "1. Talvez você tenha digitado carateres inválidos para o nome da sala;" & vbCrLf & _
        "2. Talvez a rede esteja com problemas;" & vbCrLf & _
        "3. Talvez a rede não permita criar pastas no servidor.", vbCritical, "Marcius - Bate Papo"
    Resume SaiSub
End Sub

Private Sub cmdSair_Click()
    End
End Sub

Private Sub cmdSobre_Click()
    MsgBox "Criado por: Marcius C. Bezerra" & vbCrLf & _
        "Ano: 1997" & vbCrLf & vbCrLf & "Todos os direitos reservados.", , "Sobre ..."

End Sub

Private Sub Form_Load()
    On Error GoTo Erro
    Dim Diretorio As String
    Dim i As Integer
Comeco:
    strServerPath = FU_Le_MeuIni("Opções", "CaminhoDoServidor", 255)
    If Trim(strServerPath) = "" Then
        MsgBox "No arquivo INI, escreva na parte CaminhoDoServidor " & _
            "o endereço do computador que você quer usar " & _
            "como servidor e o nome de uma pasta que, " & _
            "se não existir será criada no servidor." & vbCrLf & vbCrLf & _
            "Ex.: CaminhoDoServidor=\\Servidor\HD1\Salas" & vbCrLf & vbCrLf & _
            "Todos os usuários do Bate Papo devem ter a " & _
            "mesma configuração no seu arquivo INI.", , "Marcius - Bate Papo"
        Dim Pa As String
        Pa = App.Path
        If Right(Pa, 1) <> "\" Then Pa = Pa + "\"
        Call Shell("notepad " & Chr$(34) & Pa + "Papo.ini" & Chr$(34), vbNormalFocus)
        If MsgBox("Você já configurou o INI ?", vbQuestion + vbYesNo, "Marcius - Bate Papo") = vbNo Then
            End
        End If
        GoTo Comeco
    End If
    If Right(strServerPath, 1) <> "\" Then strServerPath = strServerPath & "\"
    If Dir(Left(strServerPath, Len(strServerPath) - 1), 16) = "" Then
        MkDir Left(strServerPath, Len(strServerPath) - 1)
    End If
    Diretorio = Dir(strServerPath, 16)
    lstSalas.Clear
    Do Until Diretorio = ""
        If Diretorio <> "." And Diretorio <> ".." And GetAttr(strServerPath & Diretorio) = 16 Then
            lstSalas.AddItem Diretorio
            i = i + 1
        End If
        Diretorio = Dir
    Loop
SaiSub:
    Exit Sub
Erro:
    MsgBox "Não foi possível criar a sala:" & vbCrLf & vbCrLf & _
        "1. Talvez a rede esteja com problemas;" & vbCrLf & _
        "2. Talvez a rede não permita criar pastas no servidor.", vbCritical, "Marcius - Bate Papo"
    Resume SaiSub
End Sub

Function NumeroDeUsuarios(Sala As String) As Integer
    On Error GoTo Erro
    Dim Arquivo As String
    Arquivo = Dir(strServerPath & Sala & "\*.*")
    Do Until Arquivo = ""
        NumeroDeUsuarios = NumeroDeUsuarios + 1
        Arquivo = Dir
    Loop
SaiFun:
    Exit Function
Erro:
    MsgBox "Não foi possível a conexão, deve haver problemas na rede.", vbCritical, "Marcius - Bate Papo"
    Resume SaiFun
End Function

Private Sub lstSalas_Click()
    If lstSalas.ListCount = 0 Then Exit Sub
    lblQuant.Caption = "Sala " & lstSalas.List(lstSalas.ListIndex) & ": " & NumeroDeUsuarios(lstSalas.List(lstSalas.ListIndex)) & " usuários."
End Sub

Private Sub txtApelido_Change()
    If Len(Trim(txtApelido)) > 0 Then
        cmdEntrar.Enabled = True
    Else
        cmdEntrar.Enabled = False
    End If
End Sub

Private Sub txtApelido_LostFocus()
    txtApelido = Trim(txtApelido)
End Sub

