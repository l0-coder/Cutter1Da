Attribute VB_Name = "mDataFile"
Option Explicit

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       Cutter1Da
' Procedure  :       OpenInputFile
' Description:       打开输入文件
' Created by :       l.x.q
' Machine    :       LXQING
' Date-Time  :       2004-6-16-23:17:05
'
' Parameters :       strFile
'--------------------------------------------------------------------------------
'</CSCM>
Public Function OpenInputFile(ByVal strFile As String) As Integer

    Dim iFile As Integer

    On Error Resume Next
    iFile = FreeFile()
    If iFile Then
        Open strFile For Input As #iFile
        If Err.Number Then
            iFile = 0
        End If

    End If

    OpenInputFile = iFile

End Function

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       Cutter1Da
' Procedure  :       OpenOutputFile
' Description:       打开输出文件
' Created by :       l.x.q
' Machine    :       LXQING
' Date-Time  :       2004-6-16-23:17:32
'
' Parameters :       strFile
'--------------------------------------------------------------------------------
'</CSCM>
Public Function OpenOutputFile(ByVal strFile As String) As Integer

    Dim iFile As Integer

    On Error Resume Next
    iFile = FreeFile()
    If iFile Then
        Open strFile For Output As #iFile
        If Err.Number Then
            iFile = 0
        End If

    End If

    OpenOutputFile = iFile

End Function

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       Cutter1Da
' Procedure  :       OpenAppendFile
' Description:       以追加模式打开文件
' Created by :       l.x.q
' Machine    :       LXQING
' Date-Time  :       2004-6-17-0:47:29
'
' Parameters :       strFile
'--------------------------------------------------------------------------------
'</CSCM>
Public Function OpenAppendFile(ByVal strFile As String) As Integer

    Dim iFile As Integer

    On Error Resume Next
    iFile = FreeFile()
    If iFile Then
        Open strFile For Append As #iFile
        If Err.Number Then
            iFile = 0
        End If

    End If

    OpenAppendFile = iFile

End Function

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       Cutter1Da
' Procedure  :       CloseTextFile
' Description:       关闭指定的文件
' Created by :       l.x.q
' Machine    :       LXQING
' Date-Time  :       2004-6-17-0:17:53
'
' Parameters :       iFile
'--------------------------------------------------------------------------------
'</CSCM>
Public Sub CloseTextFile(ByVal iFile As Integer)

    On Error Resume Next
    If iFile Then
        Close #iFile
    End If

    On Error GoTo 0

End Sub

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       Cutter1Da
' Procedure  :       VerValidate
' Description:       数据文本版本验证函数
' Created by :       l.x.q
' Machine    :       LXQING
' Date-Time  :       2004-6-16-23:28:36
'
' Parameters :       sngVersion
'--------------------------------------------------------------------------------
'</CSCM>
Public Function VerValidate(ByVal sngVersion As Single) As String

    If Round(sngVersion, 1) <> VER_DATA Then
        VerValidate = "数据文本的版本不匹配" & vbCrLf & vbCrLf & _
            "所需版本: [" & VER_DATA & "], 文件版本: [" & sngVersion & "]"
    End If

End Function

