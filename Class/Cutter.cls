VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Cutter"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Option Explicit

Private m_Layouts() As PoleLayout
Private m_Poles As Long

Private m_PoleStart As Long
Private m_PoleMid As Long
Private m_PoleEnd As Long
Private m_PoleOffcut As Long
Private m_PoleWaste As Long
Private m_PoleMaxWaste As Long
Private m_OffcutLimited As Boolean
Private m_OffcutFirst As Boolean
Private m_SizeAllowed As Long

Private m_DataFile As String
Private m_ResFile As String
Private m_ActivePole As Long
Private m_Message As String
Private m_SectionCount As Long
Private m_ActiveSection As Long

Property Get m_Conn() As ADODB.Connection

End Property
 
Property Set m_Conn(ByVal RHS As ADODB.Connection)

End Property
  
Property Get m_Mdb() As String
   
End Property

Property Let m_Mdb(ByVal RHS As String)
 
End Property

Public Property Get SectionQuantity() As Long

End Property

Public Property Get SectionLength() As Single

End Property

Public Property Get ActiveSection() As Long

End Property

Public Property Let ActiveSection(ByVal Value As Long)

End Property

Public Property Get SectionCount() As Long

    If m_ActivePole >= 1 And m_ActivePole <= m_Poles Then
        SectionCount = m_Layouts(m_ActivePole).ConcurrentQty
    Else
        SectionCount = 0
    End If
    
End Property

Public Property Get IdentifierLayout() As String

    If m_ActivePole >= 1 And m_ActivePole <= m_Poles Then
        IdentifierLayout = m_Layouts(m_ActivePole).IdentifierLayout
    Else
        IdentifierLayout = ""
    End If

End Property

Public Property Get LengthLayout() As String
    
    If m_ActivePole >= 1 And m_ActivePole <= m_Poles Then
        LengthLayout = m_Layouts(m_ActivePole).LengthLayout
    Else
        LengthLayout = ""
    End If
    
End Property

Public Property Get Quantity() As Long

    If m_ActivePole >= 1 And m_ActivePole <= m_Poles Then
        Quantity = m_Layouts(m_ActivePole).Quantity
    Else
        Quantity = 0
    End If

End Property

Public Property Get Identifier() As String

    If m_ActivePole >= 1 And m_ActivePole <= m_Poles Then
        Identifier = m_Layouts(m_ActivePole).Identifier
    End If

End Property

Public Property Get OffcutLength() As Long

    If m_ActivePole >= 1 And m_ActivePole <= m_Poles Then
        OffcutLength = m_Layouts(m_ActivePole).OffcutLength
    Else
        OffcutLength = 0
    End If

End Property

Public Property Get Message() As String

    Message = m_Message

End Property

Public Property Get Efficiency() As Single

    If m_ActivePole >= 1 And m_ActivePole <= m_Poles Then
        Efficiency = m_Layouts(m_ActivePole).Efficiency
    End If

End Property

Public Property Get Length() As Long

    If m_ActivePole >= 1 And m_ActivePole <= m_Poles Then
        Length = m_Layouts(m_ActivePole).Length
    End If

End Property

Public Property Get ActivePole() As Long

    ActivePole = m_ActivePole

End Property

Public Property Let ActivePole(ByVal Value As Long)

    If Value >= 1 And Value <= m_Poles Then
        m_ActivePole = Value
    Else
        m_ActivePole = 0
    End If

End Property

Public Property Get Poles() As Long

    Poles = m_Poles

End Property

Public Property Get ResFile() As String

    ResFile = m_ResFile

End Property

Public Property Let ResFile(ByVal Value As String)

    m_ResFile = Value

End Property

Public Property Get DataFile() As String

    DataFile = m_DataFile

End Property

Public Property Let DataFile(ByVal Value As String)

    m_DataFile = Value

End Property

Public Property Get OffcutFirst() As Boolean

    OffcutFirst = m_OffcutFirst

End Property

Public Property Let OffcutFirst(ByVal Value As Boolean)

    m_OffcutFirst = Value

End Property

Public Property Get OffcutLimited() As Boolean

    OffcutLimited = m_OffcutLimited

End Property

Public Property Let OffcutLimited(ByVal Value As Boolean)

    m_OffcutLimited = Value

End Property

Public Property Get PoleMaxWaste() As Long

    PoleMaxWaste = m_PoleMaxWaste

End Property

Public Property Let PoleMaxWaste(ByVal Value As Long)

    m_PoleMaxWaste = Value

End Property

Public Property Get PoleWaste() As Long

    PoleWaste = m_PoleWaste

End Property

Public Property Let PoleWaste(ByVal Value As Long)

    m_PoleWaste = Value

End Property

Public Property Get PoleOffcut() As Long

    PoleOffcut = m_PoleOffcut

End Property

Public Property Let PoleOffcut(ByVal Value As Long)

    m_PoleOffcut = Value

End Property

Public Property Get SizeAllowed() As Long

    SizeAllowed = m_SizeAllowed

End Property

Public Property Let SizeAllowed(ByVal Value As Long)

    m_SizeAllowed = Value

End Property

Public Property Get PoleEnd() As Long

    PoleEnd = m_PoleEnd

End Property

Public Property Let PoleEnd(ByVal Value As Long)

    m_PoleEnd = Value

End Property

Public Property Get PoleMid() As Long

    PoleMid = m_PoleMid

End Property

Public Property Let PoleMid(ByVal Value As Long)

    m_PoleMid = Value

End Property

Public Property Get PoleStart() As Long

    PoleStart = m_PoleStart

End Property

Public Property Let PoleStart(ByVal Value As Long)

    m_PoleStart = Value

End Property

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       Cutter1Da
' Procedure  :       Layout
' Description:       优化函数外部接口
' Created by :       Project Administrator
' Machine    :       LXQING
' Date-Time  :       2002-9-3-13:59:51
'
' Parameters :       blnQuickly
'--------------------------------------------------------------------------------
'</CSCM>
Public Function Layout(Optional ByVal blnQuickly As Boolean = False) As Long
                
    Dim arrPart(1 To LEN_PART) As Part
    Dim arrRawPart(1 To LEN_PART) As Part
    Dim arrIdentifier(1 To LEN_IDENTIFIER) As PartIdentifier
    Dim arrRawIdentifier(1 To LEN_IDENTIFIER) As PartIdentifier
    Dim arrSolution() As Solution
    Dim lngPartQty As Long
    Dim lngRawPartQty As Long
    Dim lngIDQty As Long
    Dim lngRawIDQty As Long
    Dim lngSolutionQty As Long
    Dim udtPara As OptimumParameter
    Dim arrTimePoint(1 To 4) As Date
    
    '设置第一个时间点
    arrTimePoint(1) = Now()
    
    '初始化参数对象
    Call InitParameter(udtPara)
            
    '读取数据文件
    m_Message = ReadData(arrPart, arrRawPart, arrIdentifier, arrRawIdentifier, udtPara, lngPartQty, lngRawPartQty, lngIDQty, lngRawIDQty, m_DataFile)
    If Len(m_Message) Then
        Layout = 4
        Exit Function
    End If
    
    '为保持兼容性, 用属性修正参数
    If udtPara.ParaDeliverStyle = 0 Then
        '通过属性传递参数
        Call ReviseParameter(udtPara)
    End If
    
    '设置第二隔时间点
    arrTimePoint(2) = Now()
    
    '执行优化操作
    Select Case udtPara.OptimumStyle
        Case 2
            '最佳优先
            If blnQuickly Then
                m_Message = SearchTimeFirst(arrPart, arrRawPart, arrSolution, lngPartQty, lngRawPartQty, lngSolutionQty, udtPara)
            Else
                m_Message = SearchBestFirst(arrPart, arrRawPart, arrSolution, lngPartQty, lngRawPartQty, lngSolutionQty, udtPara)
            End If
            
        Case 5
            '模拟人工优化算法
            m_Message = SearchSimulateHand()
            
            '        Case 0
            '            '改进型的穷举法, 从大到小搜索型
            '
            '        Case 1
            '            '改进型的穷举法, 从小到大搜索型
            '
            '        Case 3
            '            '贪婪法
            '
            '        Case 4
            '            '分枝界定法
            
        Case Else
            '不支持的搜索算法
            m_Message = "不支持的优化算法 [ " & udtPara.OptimumStyle & "]"
            
    End Select

    If Len(m_Message) Then
        Layout = 5
        Exit Function
    End If
    
    '设置第三个时间点
    arrTimePoint(3) = Now()
    
    If Len(m_Message) = 0 Then
        If udtPara.ResultDeliverStyle = 0 Then
            '保存结果到属性
            m_Message = WriteResultToProperty(arrPart, arrRawPart, arrSolution, arrIdentifier, arrRawIdentifier, lngSolutionQty, lngIDQty, lngRawIDQty, udtPara.IdentifierEnabled)
        Else
            '设置第四个时间点
            arrTimePoint(4) = Now()
        
            '保存优化结果到文件
            m_Message = WriteResultToFile(arrPart, arrRawPart, arrSolution, arrIdentifier, arrRawIdentifier, arrTimePoint, lngSolutionQty, lngIDQty, lngRawIDQty, udtPara.IdentifierEnabled, m_ResFile)
        End If

        If Len(m_Message) Then
            Layout = 6
            Exit Function
        End If

    End If

    '释放数组空间
    Erase arrSolution
    Erase arrRawIdentifier
    Erase arrIdentifier
    Erase arrRawPart
    Erase arrPart
    
    '返回正确代码
    Layout = 0

End Function

Private Sub Class_Initialize()

    '

End Sub

Private Sub Class_Terminate()
    
    '删除数组
    Erase m_Layouts
    
End Sub

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       Optimum1Dc
' Procedure  :       ReadData
' Description:       数据读取函数
' Created by :       l.x.q
' Machine    :       LXQING
' Date-Time  :       2004-6-16-23:00:31
'
' Parameters :       strDataFile
'--------------------------------------------------------------------------------
'</CSCM>
Private Function ReadData( _
       ByRef arrPart() As Part, _
       ByRef arrRawPart() As Part, _
       ByRef arrIdentifier() As PartIdentifier, _
       ByRef arrRawIdentifier() As PartIdentifier, _
       ByRef udtPara As OptimumParameter, _
       ByRef nPartQty As Long, _
       ByRef nRawPartRowQty As Long, _
       ByRef nIDQty As Long, _
       ByRef nRawIDQty As Long, _
       ByVal strDataFile As String) As String

    Dim strLine As String
    Dim iFile As Integer
    Dim lngSection As Long

    On Error GoTo ErrorMsg
    Err.Clear
    '初始化
    iFile = OpenInputFile(strDataFile)
    If iFile <= 0 Then
        ReadData = "Open data file '" & strDataFile & "' failure"
        Exit Function
    End If
    
    lngSection = 0
    
    '读取文件
    Do Until EOF(iFile)
        Line Input #iFile, strLine
        strLine = Trim$(strLine)
        If Len(strLine) Then

            Select Case strLine

                Case "[Version]"
                    '进入版本节
                    lngSection = 1

                Case "[Stuff]"
                    '进入原料节
                    lngSection = 2

                Case "[Product]"
                    '进入产品节
                    lngSection = 3
                
                Case "[Parameter]"
                    '进入参数节
                    lngSection = 4
                    
                Case Else
                    If lngSection = 1 Then
                        '版本数据
                        ReadData = VerValidate(Val(strLine))
                    ElseIf lngSection = 2 Then
                        '原料数据
                        ReadData = AddOneRawPart(arrRawPart, arrRawIdentifier, nRawPartRowQty, nRawIDQty, strLine, udtPara.IdentifierEnabled)
                    ElseIf lngSection = 3 Then
                        '产品数据
                        ReadData = AddOnePart(arrPart, arrIdentifier, nPartQty, nIDQty, strLine, udtPara.IdentifierEnabled)
                    ElseIf lngSection = 4 Then
                        '参数数据
                        ReadData = AddOneParameter(udtPara, strLine)
                    Else
                        '无效数据
                    End If

                    If Len(ReadData) Then Exit Do
            End Select

        End If

    Loop

    '关闭数据文件
    CloseTextFile iFile
    On Error GoTo 0
    Exit Function

ErrorMsg:
    '关闭数据文件
    CloseTextFile iFile
    ReadData = "ReadData: " & Err.Description
    On Error GoTo 0

End Function

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       Optimum1Dc
' Procedure  :       WriteResultToFile
' Description:       写入排料方案函数
' Created by :       l.x.q
' Machine    :       LXQING
' Date-Time  :       2004-6-16-23:01:51
'
' Parameters :       strResult
'--------------------------------------------------------------------------------
'</CSCM>
Private Function WriteResultToFile( _
       ByRef arrPart() As Part, _
       ByRef arrRawPart() As Part, _
       ByRef arrSolution() As Solution, _
       ByRef arrIdentifier() As PartIdentifier, _
       ByRef arrRawIdentifier() As PartIdentifier, _
       ByRef arrTimePoint() As Date, _
       ByVal nSolutionQty As Long, _
       ByVal nIDQty As Long, _
       ByVal nRawIDQty As Long, _
       ByVal blnIdentifierEnabled As Boolean, _
       ByVal strResFile As String) As String
    
    Dim arrIDPair(1 To LEN_SECTION, 1 To 2) As Long
    Dim arrIdentifierQty(1 To LEN_IDENTIFIER) As Long
    Dim arrRawIdentifierQty(1 To LEN_IDENTIFIER) As Long
    Dim strLine As String
    Dim strIDLine As String
    Dim strIdentifier As String
    Dim lngCount As Long
    Dim lngPartCount As Long
    Dim lngRawPartCount As Long
    Dim lngPairCount As Long
    Dim lngIDLayoutQty As Long
    Dim lngRawPartQty As Long
    Dim lngIDPairQty As Long
    Dim lngMaxUsed As Long
    Dim iFile As Integer
    
    On Error GoTo ErrorMsg
    Err.Clear
    '打开输出结果文件
    iFile = OpenOutputFile(strResFile)
    If iFile <= 0 Then
        WriteResultToFile = "Open result file " & strResFile & " failure"
        Exit Function
    End If
    
    '写入版本信息
    Print #iFile, "[Version]"
    Print #iFile, VER_RESULT
    Print #iFile,
    
    '写入排列方案
    Print #iFile, "[Layout]"
    
    '拷贝标识数组中的数量
    For lngCount = 1 To nIDQty
        arrIdentifierQty(lngCount) = arrIdentifier(lngCount).Quantity
    Next

    For lngCount = 1 To nRawIDQty
        arrRawIdentifierQty(lngCount) = arrRawIdentifier(lngCount).Quantity
    Next
    
    For lngCount = 1 To nSolutionQty
        '写入方案信息
        With arrSolution(lngCount)
            strLine = ""
            For lngPartCount = 1 To .RealSizeQty
                '数字方案
                strLine = strLine & IIf(Len(strLine), ", ", "") & _
                   arrPart(.Index(lngPartCount)).Length / SCALEK & "*" & .Quantity(lngPartCount)
            Next

            lngIDLayoutQty = 0
            strIdentifier = ""
            If blnIdentifierEnabled Then
                '标识启用
                lngRawPartQty = .RawQuantity

                Do While lngRawPartQty
                    '查找原料标识
                    For lngRawPartCount = 1 To nRawIDQty
                        If arrRawPart(.RawIndex).Length = arrRawIdentifier(lngRawPartCount).Length Then
                            If arrRawIdentifier(lngRawPartCount).Quantity >= 0 Then
                                Exit For
                            End If

                        End If

                    Next
                    
                    If lngRawPartCount > nRawIDQty Then
                        '找不到指定长度并且数量大于零的原料
                        Debug.Assert False
                    End If
                    
                    '构造一个 Identifier 排料方案
                    lngMaxUsed = ConstructIdentifierLayout(arrPart, arrRawPart, arrIdentifier, arrIDPair, arrSolution(lngCount), nIDQty, nRawIDQty, lngIDPairQty)
                    
                    If .ConcurrentQty > 1 Then
                        If lngMaxUsed Mod .ConcurrentQty Then
                            lngMaxUsed = lngMaxUsed - (lngMaxUsed Mod .ConcurrentQty)
                        End If

                    End If
                    
                    If lngMaxUsed > 0 Then
                        '存在 Identifier 排料方案
                        If arrRawIdentifierQty(lngRawPartCount) > 0 Then
                            '原料的使用数量有限，调整最大使用数量
                            If lngMaxUsed > arrRawIdentifier(lngRawPartCount).Quantity Then
                                lngMaxUsed = arrRawIdentifier(lngRawPartCount).Quantity
                            End If

                        End If
                        
                        If lngMaxUsed > lngRawPartQty Then
                            '正常情况下应该不会出现这种情况
                            'Debug.Assert False
                            lngMaxUsed = lngRawPartQty
                        End If

                        '构造标识方案
                        strIDLine = ""
                        For lngPairCount = 1 To lngIDPairQty
                            With arrIdentifier(arrIDPair(lngPairCount, 1))
                                strIDLine = strIDLine & IIf(Len(strIDLine), ", ", vbNullString) & Trim$(.ID) & "*" & arrIDPair(lngPairCount, 2)
                                '减少产品标识的数量
                                arrIdentifier(arrIDPair(lngPairCount, 1)).Quantity = arrIdentifier(arrIDPair(lngPairCount, 1)).Quantity - arrIDPair(lngPairCount, 2) * lngMaxUsed
                            End With

                        Next
                            
                        strIDLine = Trim$(arrRawIdentifier(lngRawPartCount).ID) & "; " & strIDLine & "; " & lngMaxUsed
                        
                        '增加一个标识方案行
                        lngRawPartQty = lngRawPartQty - lngMaxUsed
                        lngIDLayoutQty = lngIDLayoutQty + 1
                        strIdentifier = strIdentifier & IIf(Len(strIdentifier), vbCrLf, vbNullString) & strIDLine
                        
                        If arrRawIdentifierQty(lngRawPartCount) > 0 Then
                            '原料的使用数量有限，减少原料标识的数量
                            arrRawIdentifier(lngRawPartCount).Quantity = arrRawIdentifier(lngRawPartCount).Quantity - lngMaxUsed
                        End If

                    Else
                        '不存在 Identifier 排料方案
                        Debug.Assert False
                        strIdentifier = "Can't find identifier layout for [" & strLine & "]"
                        Exit Do
                    End If

                Loop

                Print #iFile, lngCount & "; " & IIf(.RawLength > 0, .RawLength, arrRawPart(.RawIndex).Length) / SCALEK & "; " & strLine & "; " & .Offcut / SCALEK & "; " & .RawQuantity & "; " & lngIDLayoutQty & ";" & .ConcurrentQty
                Print #iFile, strIdentifier
            Else
                '标识不启用
                Print #iFile, lngCount & "; " & IIf(.RawLength > 0, .RawLength, arrRawPart(.RawIndex).Length) / SCALEK & "; " & strLine & "; " & .Offcut / SCALEK & "; " & .RawQuantity & "; 0"
            End If

        End With

        If lngCount <= nSolutionQty Then
            Print #iFile,
        End If

    Next
    
    '写入时间耗费节
    Print #iFile, "[Time Elapse]"
    arrTimePoint(1) = arrTimePoint(2) - arrTimePoint(1)
    Print #iFile, "Read data from file: "; Tab(30); _
       Hour(arrTimePoint(1)) & ":" & Minute(arrTimePoint(1)) & ":" & Second(arrTimePoint(1))
    arrTimePoint(2) = arrTimePoint(3) - arrTimePoint(2)
    Print #iFile, "Optimizing: "; Tab(30); _
       Hour(arrTimePoint(2)) & ":" & Minute(arrTimePoint(2)) & ":" & Second(arrTimePoint(2))
    arrTimePoint(3) = arrTimePoint(4) - arrTimePoint(3)
    Print #iFile, "Write result to property: "; Tab(30); _
       Hour(arrTimePoint(3)) & ":" & Minute(arrTimePoint(3)) & ":" & Second(arrTimePoint(3))
    arrTimePoint(4) = Now() - arrTimePoint(4)
    Print #iFile, "Write result to file: "; Tab(30); _
       Hour(arrTimePoint(4)) & ":" & Minute(arrTimePoint(4)) & ":" & Second(arrTimePoint(4))
    
    '关闭文件
    CloseTextFile (iFile)
    
    '恢复标识数组中的数量
    For lngCount = 1 To nIDQty
        arrIdentifier(lngCount).Quantity = arrIdentifierQty(lngCount)
    Next

    For lngCount = 1 To nRawIDQty
        arrRawIdentifier(lngCount).Quantity = arrRawIdentifierQty(lngCount)
    Next

    '删除数组
    Erase arrRawIdentifierQty
    Erase arrIdentifierQty
    Erase arrIDPair
    
    On Error GoTo 0
    Exit Function
    
ErrorMsg:
    If iFile Then Close #iFile
    WriteResultToFile = "WriteResultToFile, " & Err.Description
    On Error GoTo 0

End Function

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       Cutter1Da
' Procedure  :       ConstructIdentifierLayout
' Description:       根据排料方案的信息构造标识排料方案, 返回方案的可用数量
' Created by :       l.x.q
' Machine    :       LXQING
' Date-Time  :       2005-1-22-16:58:43
'
' Parameters :       arrRawPart()
'                    arrSolution()
'                    arrIdentifier()
'                    arrRawIdentifier()
'                    arrIDPair()
'                    udtSolution
'                    nIDQty
'                    nRawIDQty
'                    nIDPairQty
'--------------------------------------------------------------------------------
'</CSCM>
Private Function ConstructIdentifierLayout( _
       ByRef arrPart() As Part, _
       ByRef arrRawPart() As Part, _
       ByRef arrIdentifier() As PartIdentifier, _
       ByRef arrIDPair() As Long, _
       ByRef udtSolution As Solution, _
       ByVal nIDQty As Long, _
       ByVal nRawIDQty As Long, _
       ByRef nIDPairQty As Long) As Long

    Dim arrIdentifierQty(1 To LEN_IDENTIFIER) As Long
    Dim lngCount As Long
    Dim lngFind As Long
    Dim lngFindBase As Long
    Dim lngPartQty As Long
    
    On Error GoTo ErrorMsg
    Err.Clear
    '拷贝标识数组中的数量
    For lngCount = 1 To nIDQty
        arrIdentifierQty(lngCount) = arrIdentifier(lngCount).Quantity
    Next

    nIDPairQty = 0
    With udtSolution
        lngFindBase = 1
        For lngCount = 1 To .RealSizeQty
            lngPartQty = .Quantity(lngCount)
            Do While lngPartQty > 0
                For lngFind = lngFindBase To nIDQty
                    '按长度查找产品标识
                    If arrPart(.Index(lngCount)).Length = arrIdentifier(lngFind).Length Then
                        If arrIdentifierQty(lngFind) > 0 Then
                            nIDPairQty = nIDPairQty + 1
                            arrIDPair(nIDPairQty, 1) = lngFind
                            If arrIdentifierQty(lngFind) >= lngPartQty Then
                                arrIDPair(nIDPairQty, 2) = lngPartQty
                                arrIdentifierQty(lngFind) = arrIdentifierQty(lngFind) - lngPartQty
                                lngPartQty = 0
                                Exit For
                            Else
                                arrIDPair(nIDPairQty, 2) = arrIdentifier(lngFind).Quantity
                                lngPartQty = lngPartQty - arrIDPair(nIDPairQty, 2)
                                arrIdentifierQty(lngFind) = 0
                            End If

                        End If

                    End If

                Next

                If lngFind > nIDQty Then
                    '正常情况下不应该出现这种情况
                    'Debug.Assert False
                    Exit Function
                Else
                    'lngFindBase = lngFind + 1
                End If

            Loop

        Next

    End With
                    
    '计算方案最大的使用数量
    ConstructIdentifierLayout = 2147483647
    For lngFind = 1 To nIDPairQty
        With arrIdentifier(arrIDPair(lngFind, 1))
            If Int(.Quantity / arrIDPair(lngFind, 2)) < ConstructIdentifierLayout Then
                ConstructIdentifierLayout = Int(.Quantity / arrIDPair(lngFind, 2))
            End If

        End With

    Next

    On Error GoTo 0
    Exit Function
    
ErrorMsg:
    ConstructIdentifierLayout = -1
    On Error GoTo 0
    
End Function

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       Cutter1Da
' Procedure  :       WriteResultToProperty
' Description:       写入结果到属性中
' Created by :       l.x.q
' Machine    :       LXQING
' Date-Time  :       2005-1-12-15:05:18
'
' Parameters :       arrRawPart()
'                    arrSolution()
'                    nSolutionQty
'                    strResFile
'--------------------------------------------------------------------------------
'</CSCM>
Private Function WriteResultToProperty( _
       ByRef arrPart() As Part, _
       ByRef arrRawPart() As Part, _
       ByRef arrSolution() As Solution, _
       ByRef arrIdentifier() As PartIdentifier, _
       ByRef arrRawIdentifier() As PartIdentifier, _
       ByVal nSolutionQty As Long, _
       ByVal nIDQty As Long, _
       ByVal nRawIDQty As Long, _
       ByVal blnIdentifierEnabled As Boolean) As String
    
    Dim arrIDPair(1 To LEN_SECTION, 1 To 2) As Long
    Dim arrIdentifierQty(1 To LEN_IDENTIFIER) As Long
    Dim arrRawIdentifierQty(1 To LEN_IDENTIFIER) As Long
    Dim strLine As String
    Dim strIDLine As String
    Dim strIdentifier As String
    Dim lngCount As Long
    Dim lngPartCount As Long
    Dim lngRawPartCount As Long
    Dim lngPairCount As Long
    Dim lngIDLayoutQty As Long
    Dim lngRawPartQty As Long
    Dim lngIDPairQty As Long
    Dim lngMaxUsed As Long
    
    On Error GoTo ErrorMsg
    Err.Clear
    '初始化
    If nSolutionQty > 0 Then
        ReDim m_Layouts(1 To LEN_SOLUTION)
        m_Poles = 0
    Else
        Erase m_Layouts
        m_Poles = 0
        Exit Function
    End If
    
    '拷贝标识数组中的数量
    For lngCount = 1 To nIDQty
        arrIdentifierQty(lngCount) = arrIdentifier(lngCount).Quantity
    Next

    For lngCount = 1 To nRawIDQty
        arrRawIdentifierQty(lngCount) = arrRawIdentifier(lngCount).Quantity
    Next
    
    For lngCount = 1 To nSolutionQty
        '写入方案信息
        With arrSolution(lngCount)
            strLine = ""
            For lngPartCount = 1 To .RealSizeQty
                '数字方案
                strLine = strLine & IIf(Len(strLine), ", ", "") & _
                   arrPart(.Index(lngPartCount)).Length / SCALEK & "*" & .Quantity(lngPartCount)
            Next

            If blnIdentifierEnabled Then
                '标识启用
                lngRawPartQty = .RawQuantity

                Do While lngRawPartQty
                    '查找原料标识
                    For lngRawPartCount = 1 To nRawIDQty
                        If arrRawPart(.RawIndex).Length = arrRawIdentifier(lngRawPartCount).Length Then
                            If arrRawIdentifier(lngRawPartCount).Quantity >= 0 Then
                                Exit For
                            End If

                        End If

                    Next

                    If lngRawPartCount > nRawIDQty Then
                        '找不到指定长度并且数量大于零的原料
                        Debug.Assert False
                    End If
                    
                    '构造一个 Identifier 排料方案
                    lngMaxUsed = ConstructIdentifierLayout(arrPart, arrRawPart, arrIdentifier, arrIDPair, arrSolution(lngCount), nIDQty, nRawIDQty, lngIDPairQty)
                    
                    If lngMaxUsed > 0 Then
                        '存在 Identifier 排料方案
                        If arrRawIdentifierQty(lngRawPartCount) > 0 Then
                            '原料的使用数量有限，调整最大使用数量
                            If lngMaxUsed > arrRawIdentifier(lngRawPartCount).Quantity Then
                                lngMaxUsed = arrRawIdentifier(lngRawPartCount).Quantity
                            End If

                        End If
                        
                        If lngMaxUsed > lngRawPartQty Then
                            '正常情况下应该不会出现这种情况
                            'Debug.Assert False
                            lngMaxUsed = lngRawPartQty
                        End If

                        '构造标识方案
                        strIDLine = ""
                        For lngPairCount = 1 To lngIDPairQty
                            With arrIdentifier(arrIDPair(lngPairCount, 1))
                                strIDLine = strIDLine & IIf(Len(strIDLine), ", ", vbNullString) & Trim$(.ID) & "*" & arrIDPair(lngPairCount, 2)
                                '减少产品标识的数量
                                arrIdentifier(arrIDPair(lngPairCount, 1)).Quantity = arrIdentifier(arrIDPair(lngPairCount, 1)).Quantity - arrIDPair(lngPairCount, 2) * lngMaxUsed
                            End With

                        Next
                                                    
                        '增加一个标识方案行
                        lngRawPartQty = lngRawPartQty - lngMaxUsed
                        
                        If arrRawIdentifierQty(lngRawPartCount) > 0 Then
                            '原料的使用数量有限，减少原料标识的数量
                            arrRawIdentifier(lngRawPartCount).Quantity = arrRawIdentifier(lngRawPartCount).Quantity - lngMaxUsed
                        End If

                    Else
                        '不存在 Identifier 排料方案
                        Debug.Assert False
                        strIdentifier = "Can't find identifier layout for [" & strLine & "]"
                    End If

                    If m_Poles >= LEN_SOLUTION Then
                        WriteResultToProperty = "系统最多允许 [" & LEN_SOLUTION & "] 个切割方案"
                        Exit Function
                    End If

                    m_Poles = m_Poles + 1
                    m_Layouts(m_Poles).Length = arrRawIdentifier(lngRawPartCount).Length / SCALEK
                    m_Layouts(m_Poles).Quantity = lngMaxUsed
                    m_Layouts(m_Poles).OffcutLength = Int(.Offcut / SCALEK)
                    m_Layouts(m_Poles).ConcurrentQty = .ConcurrentQty
                    With m_Layouts(m_Poles)
                        .Efficiency = Round((1 - .OffcutLength / .Length) * 100, 2)
                        .LengthLayout = strLine
                        .Identifier = Trim$(arrRawIdentifier(lngRawPartCount).ID)
                        .IdentifierLayout = strIDLine
                    End With
                    
                    If lngMaxUsed <= 0 Then Exit Do
                Loop

            Else
                '标识不启用
                If m_Poles >= LEN_SOLUTION Then
                    WriteResultToProperty = "系统最多允许 [" & LEN_SOLUTION & "] 个切割方案"
                    Exit Function
                End If

                m_Poles = m_Poles + 1
                m_Layouts(m_Poles).Length = IIf(.RawLength > 0, .RawLength, arrRawPart(.RawIndex).Length) / SCALEK
                m_Layouts(m_Poles).Quantity = .RawQuantity
                m_Layouts(m_Poles).OffcutLength = Int(.Offcut / SCALEK)
                m_Layouts(m_Poles).ConcurrentQty = .ConcurrentQty
                With m_Layouts(m_Poles)
                    .Efficiency = Round((1 - .OffcutLength / .Length) * 100, 2)
                    .LengthLayout = strLine
                    .Identifier = ""
                    .IdentifierLayout = ""
                End With

            End If

        End With

    Next
    
    '重新定义数组的大小
    ReDim Preserve m_Layouts(1 To m_Poles)
    
    '恢复标识数组中的数量
    For lngCount = 1 To nIDQty
        arrIdentifier(lngCount).Quantity = arrIdentifierQty(lngCount)
    Next

    For lngCount = 1 To nRawIDQty
        arrRawIdentifier(lngCount).Quantity = arrRawIdentifierQty(lngCount)
    Next

    '删除数组
    Erase arrRawIdentifierQty
    Erase arrIdentifierQty
    Erase arrIDPair
    
    On Error GoTo 0
    Exit Function
    
ErrorMsg:
    WriteResultToProperty = "WriteResultToProperty: " & Err.Description
    On Error GoTo 0

End Function

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       Cutter1Da
' Procedure  :       ReviseParameter
' Description:       用对象属性修正系统参数
' Created by :       l.x.q
' Machine    :       LXQING
' Date-Time  :       2005-1-12-14:43:02
'
' Parameters :       udtPara
'--------------------------------------------------------------------------------
'</CSCM>
Private Sub ReviseParameter(ByRef udtPara As OptimumParameter)

    With udtPara
        .OffcutFirst = m_OffcutFirst
        .OffcutLimited = m_OffcutLimited
        .TailPreserve = m_PoleEnd * SCALEK
        .OffcutMaxWaste = m_PoleMaxWaste * SCALEK
        .CuttingWaste = m_PoleMid * SCALEK
        .OffcutPreserve = m_PoleOffcut * SCALEK
        .HeadPreserve = m_PoleStart * SCALEK
        .OffcutWaste = m_PoleWaste * SCALEK
        .MaxSizeQty = m_SizeAllowed
        
        .LongFirst = True
    End With
    
End Sub

