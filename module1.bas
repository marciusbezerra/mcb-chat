Attribute VB_Name = "Module1"
Public strApelido As String
Public strSala As String
Public strServerPath As String
Declare Function GetPrivateProfileString Lib "kernel32" Alias "GetPrivateProfileStringA" (ByVal lpApplicationName As String, ByVal lpKeyName As Any, ByVal lpDefault As String, ByVal lpReturnedString As String, ByVal nSize As Long, ByVal lpFileName As String) As Long
Public Const PASSA As String = ">>"

Function FU_Le_MeuIni(VL_Sec As String, VL_Key As String, VL_Size As Integer) As String
    On Error GoTo Erro_LeMeuINI
    Dim VL_Return As String, VL_FileName As String
    Dim VL_SizeHandle As Integer, VL_Valid As Integer
    Dim Va_Msg As String
    Const CL_Default = ""
    VL_Return = Space$(VL_Size)
    VL_SizeHandle = Len(VL_Return)
    VL_FileName = IIf(Right(App.Path, 1) <> "\", App.Path & "\Papo.ini", App.Path & "Papo.ini")
    VL_Valid = GetPrivateProfileString(VL_Sec, VL_Key, CL_Default, _
        VL_Return, VL_SizeHandle, VL_FileName)
    FU_Le_MeuIni = Left$(VL_Return, VL_Valid)
    Exit Function
Erro_LeMeuINI:
    FU_Le_MeuIni = CL_Default
    Resume Next
End Function


