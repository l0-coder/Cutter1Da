Attribute VB_Name = "mSolution"
Option Explicit

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       Cutter1Da
' Procedure  :       AddOneSolution
' Description:       增加一个方案到数组
' Created by :       l.x.q
' Machine    :       LXQING
' Date-Time  :       2004-6-16-22:06:21
'
' Parameters :       udtSolution
'--------------------------------------------------------------------------------
'</CSCM>
Public Function AddOneSolution(ByRef udtSolution As Solution) As String

    
    On Error GoTo ErrorMsg
    Err.Clear
    '    If gSolutionQty = gSolutionMultiple * LEN_SOLUTION Then
    '        '需要扩展数组
    '        gSolutionMultiple = gSolutionMultiple + 1
    '        ReDim Preserve gSolutionArray(1 To gSolutionMultiple * LEN_SOLUTION)
    '    End If

    '增加一个方案
    '    gSolutionQty = gSolutionQty + 1
    '    gSolutionArray(gSolutionQty) = udtSolution

    On Error GoTo 0
    Exit Function

ErrorMsg:
    AddOneSolution = "AddOneSolution: " & Err.Description
    On Error GoTo 0

End Function

