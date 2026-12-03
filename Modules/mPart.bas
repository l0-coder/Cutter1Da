Attribute VB_Name = "mPart"
Option Explicit

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       Cutter1Da
' Procedure  :       AddOnePart
' Description:       增加一段型材
' Created by :       l.x.q
' Machine    :       LXQING
' Date-Time  :       2004-6-16-22:00:06
'
' Parameters :       nQuantity
'--------------------------------------------------------------------------------
'</CSCM>
Public Function AddOnePart( _
       ByRef arrPart() As Part, _
       ByRef arrIdentifier() As PartIdentifier, _
       ByRef nPartQty As Long, _
       ByRef nIDQty As Long, _
       ByVal strPartLine As String, _
       ByVal blnIdentifierEnabled As Boolean) As String

    Dim Members() As String
    Dim lngLength As Long
    Dim lngFind As Long
    Dim lngCount As Long
    Dim blnAppend As Boolean
    Dim blnNewPart As Boolean
    
    On Error GoTo ErrorMsg
    Err.Clear
    '将字符串转换为数组
    If String2Array(strPartLine, Members) <> 3 Then
        AddOnePart = "Invalid part data [" & strPartLine & "]"
    ElseIf Len(Trim$(Members(1))) = 0 Then
        AddOnePart = "Part identifier is empty [" & strPartLine & "]"
    ElseIf Not IsNumber(Members(2)) Then
        AddOnePart = "Part length isn't a number [" & strPartLine & "]"
    ElseIf Not IsNumber(Members(3)) Then
        AddOnePart = "Part quantity isn't a number [" & strPartLine & "]"
    End If

    If Len(AddOnePart) Then Exit Function
        
    If InStr(Members(2), ".") Then
        '带小数的长度
        lngLength = Left$(Members(2), InStr(Members(2), ".") - 1) * SCALEK + Mid$(Members(2), InStr(Members(2), ".") + 1, 1)
    Else
        '不带小数的长度
        lngLength = CLng(Members(2)) * SCALEK
    End If

    '在产品长度表加入数据
    For lngFind = 1 To nPartQty
        If lngLength >= arrPart(lngFind).Length Then
            Exit For
        End If

    Next
    
    If lngFind > nPartQty Then
        '尾部插入
        blnAppend = True
        blnNewPart = True
    Else
        If lngLength = arrPart(lngFind).Length Then
            '存在相同长度的型材段, 增加数量
            arrPart(lngFind).Quantity = arrPart(lngFind).Quantity + Members(3)
            blnNewPart = False
        Else
            '中间插入
            blnAppend = False
            blnNewPart = True
        End If

    End If
            
    If blnNewPart Then
        If nPartQty = LEN_PART Then
            AddOnePart = "系统优化一次最多允许 " & LEN_PART & " 个产品尺寸"
            Exit Function
        End If
        
        If blnAppend Then
            '尾部追加
            nPartQty = nPartQty + 1
            arrPart(nPartQty).Length = lngLength
            arrPart(nPartQty).Quantity = Members(3)
        Else
            ' 中间插入
            For lngCount = nPartQty To lngFind Step -1
                arrPart(lngCount + 1) = arrPart(lngCount)
            Next
    
            nPartQty = nPartQty + 1
            arrPart(lngFind).Length = lngLength
            arrPart(lngFind).Quantity = Members(3)
        End If
    End If
    
    '在产品标识表加入数据
    If blnIdentifierEnabled Then
        For lngFind = 1 To nIDQty
            If lngLength > arrIdentifier(lngFind).Length Then
                Exit For
            ElseIf lngLength = arrIdentifier(lngFind).Length Then
                If Members(1) > Trim$(arrIdentifier(lngFind).ID) Then
                    'Debug.Assert False
                    Exit For
                End If

            End If

        Next
    
        If lngFind > nIDQty Then
            '尾部插入
            blnAppend = True
        Else
            If Members(1) = Trim$(arrIdentifier(lngFind).ID) Then
                '存在相同标识的型材段, 增加数量
                arrIdentifier(lngFind).Quantity = arrIdentifier(lngFind).Quantity + Members(3)
                Exit Function
            Else
                '中间插入
                blnAppend = False
            End If

        End If
    
        If nIDQty = LEN_IDENTIFIER Then
            AddOnePart = "系统一次优化最多允许 " & LEN_IDENTIFIER & " 个原料标识"
            Exit Function
        End If
    
        If blnAppend Then
            '尾部追加
            nIDQty = nIDQty + 1
            arrIdentifier(nIDQty).ID = Members(1)
            arrIdentifier(nIDQty).Length = lngLength
            arrIdentifier(nIDQty).Quantity = Members(3)
        Else
            ' 中间插入
            For lngCount = nIDQty To lngFind Step -1
                arrIdentifier(lngCount + 1) = arrIdentifier(lngCount)
            Next

            nIDQty = nIDQty + 1
            arrIdentifier(lngFind).ID = Members(1)
            arrIdentifier(lngFind).Length = lngLength
            arrIdentifier(lngFind).Quantity = Members(3)
        End If

    End If

    On Error GoTo 0
    Exit Function

ErrorMsg:
    AddOnePart = "AddOnePart: " & Err.Description
    On Error GoTo 0

End Function

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       Cutter1Da
' Procedure  :       AddOneRawPart
' Description:       增加一段原料
' Created by :       l.x.q
' Machine    :       LXQING
' Date-Time  :       2004-6-16-23:23:10
'
' Parameters :       strRawPartLine
'--------------------------------------------------------------------------------
'</CSCM>
Public Function AddOneRawPart( _
       ByRef arrRawPart() As Part, _
       ByRef arrRawIdentifier() As PartIdentifier, _
       ByRef nRawPartQty As Long, _
       ByRef nRawIDQty As Long, _
       ByVal strRawPartLine As String, _
       ByVal blnIdentifierEnabled As Boolean) As String

    Dim Members() As String
    Dim lngLength As Long
    Dim lngFind As Long
    Dim lngCount As Long
    Dim blnAppend As Boolean
    Dim blnNewRawPart As Boolean
    
    On Error GoTo ErrorMsg
    Err.Clear
    '将字符串转换为数组
    If String2Array(strRawPartLine, Members) <> 3 Then
        AddOneRawPart = "Invalid RawPart data [" & strRawPartLine & "]"
    ElseIf Len(Trim$(Members(1))) = 0 Then
        AddOneRawPart = "Raw part identifier is empty [" & strRawPartLine & "]"
    ElseIf Not IsNumber(Members(2)) Then
        AddOneRawPart = "Raw part length isn't a number [" & strRawPartLine & "]"
    ElseIf Not IsNumber(Members(3)) Then
        AddOneRawPart = "Raw part quantity isn't a number [" & strRawPartLine & "]"
    End If

    If Len(AddOneRawPart) Then Exit Function
    
    If InStr(Members(2), ".") Then
        '带小数的长度
        lngLength = Left$(Members(2), InStr(Members(2), ".") - 1) * SCALEK + Mid$(Members(2), InStr(Members(2), ".") + 1, 1)
    Else
        '不带小数的长度
        lngLength = CLng(Members(2)) * SCALEK
    End If

    '在原料长度表加入数据
    For lngFind = 1 To nRawPartQty
        If lngLength >= arrRawPart(lngFind).Length Then
            Exit For
        End If

    Next
    
    If lngFind > nRawPartQty Then
        '尾部插入
        blnAppend = True
        blnNewRawPart = True
    Else
        If lngLength = arrRawPart(lngFind).Length Then
            '存在相同长度的型材段, 增加数量
            arrRawPart(lngFind).Quantity = arrRawPart(lngFind).Quantity + Members(3)
            blnNewRawPart = False
        Else
            '中间插入
            blnAppend = False
            blnNewRawPart = True
        End If

    End If
    
    If blnNewRawPart Then
        If nRawPartQty = LEN_PART Then
            AddOneRawPart = "系统一次优化最多允许 " & LEN_PART & " 个原料尺寸"
            Exit Function
        End If
    
        If blnAppend Then
            '尾部追加
            nRawPartQty = nRawPartQty + 1
            arrRawPart(nRawPartQty).Length = lngLength
            arrRawPart(nRawPartQty).Quantity = Members(3)
        Else
            ' 中间插入
            For lngCount = nRawPartQty To lngFind Step -1
                arrRawPart(lngCount + 1) = arrRawPart(lngCount)
            Next

            nRawPartQty = nRawPartQty + 1
            arrRawPart(lngFind).Length = lngLength
            arrRawPart(lngFind).Quantity = Members(3)
        End If

    End If
    
    '在原料标识表加入数据
    If blnIdentifierEnabled Then
        For lngFind = 1 To nRawIDQty
            If lngLength > arrRawIdentifier(lngFind).Length Then
                Exit For
            ElseIf lngLength = arrRawIdentifier(lngFind).Length Then
                If Members(1) > Trim$(arrRawIdentifier(lngFind).ID) Then
                    Debug.Assert False
                    Exit For
                End If

            End If

        Next
    
        If lngFind > nRawIDQty Then
            '尾部插入
            blnAppend = True
        Else
            If Members(1) = Trim$(arrRawIdentifier(lngFind).ID) Then
                '存在相同标识的型材段, 增加数量
                arrRawIdentifier(lngFind).Quantity = arrRawIdentifier(lngFind).Quantity + Members(3)
                Exit Function
            Else
                '中间插入
                blnAppend = False
            End If

        End If
    
        If nRawIDQty = LEN_IDENTIFIER Then
            AddOneRawPart = "系统一次优化最多允许 " & LEN_IDENTIFIER & " 个原料标识"
            Exit Function
        End If
    
        If blnAppend Then
            '尾部追加
            nRawIDQty = nRawIDQty + 1
            arrRawIdentifier(nRawIDQty).ID = Members(1)
            arrRawIdentifier(nRawIDQty).Length = lngLength
            arrRawIdentifier(nRawIDQty).Quantity = Members(3)
        Else
            ' 中间插入
            For lngCount = nRawIDQty To lngFind Step -1
                arrRawIdentifier(lngCount + 1) = arrRawIdentifier(lngCount)
            Next

            nRawIDQty = nRawIDQty + 1
            arrRawIdentifier(nRawIDQty).ID = Members(1)
            arrRawIdentifier(lngFind).Length = lngLength
            arrRawIdentifier(lngFind).Quantity = Members(3)
        End If

    End If
    
    On Error GoTo 0
    Exit Function

ErrorMsg:
    AddOneRawPart = "AddOneRawPart: " & Err.Description
    On Error GoTo 0

End Function

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       Cutter1Da
' Procedure  :       AddOneParameter
' Description:       增加一个参数
' Created by :       l.x.q
' Machine    :       LXQING
' Date-Time  :       2004-6-17-1:33:49
'
' Parameters :       strParameter
'--------------------------------------------------------------------------------
'</CSCM>
Public Function AddOneParameter( _
       ByRef udtPara As OptimumParameter, _
       ByVal strParameter As String) As String

    Dim lngEqual As Long
    Dim strLeft As String
    Dim lngRight As Long

    On Error GoTo ErrorMsg
    Err.Clear
    lngEqual = InStr(strParameter, "=")
    If lngEqual Then
        '存在 = 号
        strLeft = Trim$(Left$(strParameter, lngEqual - 1))
        strParameter = Mid$(strParameter, lngEqual + 1)
        If Len(strLeft) = 0 Or (Not IsNumber(strParameter)) Then
            AddOneParameter = "Invalid parameter [" & strLeft & "=" & strParameter & "]"
            Exit Function
        End If

        lngRight = Int(CSng(strParameter) * SCALEK)
        
        With udtPara
            
            Select Case strLeft

                Case PARA_CUTTINGWASTE
                    '锯片消耗
                    .CuttingWaste = lngRight

                Case PARA_HEADPRESERVE
                    '料首保留
                    .HeadPreserve = lngRight

                Case PARA_TAILPRESERVE
                    '料尾保留
                    .TailPreserve = lngRight

                Case PARA_OFFCUTPRESERVE
                    '入库余料长度
                    .OffcutPreserve = lngRight

                Case PARA_OFFCUTWASTE
                    '废料长度
                    .OffcutWaste = lngRight
                
                Case PARA_OFFCUTMAXWASTE
                    '余料的废料长度
                    .OffcutMaxWaste = lngRight
                    
                Case PARA_OFFCUTLIMITED
                    '限制余料长度
                    .OffcutLimited = CBool(lngRight)
                    
                Case PARA_MAXSIZEQTY
                    '最大切割尺寸数
                    .MaxSizeQty = lngRight / SCALEK

                Case PARA_OFFCUTFIRST
                    '余料优先
                    .OffcutFirst = CBool(lngRight)

                Case PARA_TCUTTINGSTYLE
                    'T 型材对称切割模式
                    .TCuttingStyle = CBool(lngRight)

                Case PARA_PROFILEWIDTH
                    '型材宽度
                    .ProfileWidth = lngRight / SCALEK
                
                Case PARA_FINDRAWLENGTH
                    '查找原料长度并优化
                    .FindRawLength = CBool(lngRight)
                    
                Case PARA_FINDRAWLIMITED
                    '当需求原料根数大于等于此值时定尺优化
                    .FindRawLimited = lngRight / SCALEK
                    
                Case PARA_FINDRAWLOWER
                    '定尺优化时原料的最小长度
                    .FindRawLower = lngRight
                    
                Case PARA_FINDRAWUPPER
                    '定尺优化时原料的最大长度
                    .FindRawUpper = lngRight
                    
                Case PARA_OPTIMUMSTYLE
                    '指定优化算法
                    .OptimumStyle = lngRight / SCALEK
                    
                Case PARA_LONGFIRST
                    '长料优先
                    .LongFirst = CBool(lngRight)
                    
                Case PARA_PARADELIVERSTYLE
                    '参数传递形式, 0-属性/1-文件
                    .ParaDeliverStyle = lngRight / SCALEK
                    
                Case PARA_RESULTDELIVERSTYLE
                    '优化结果返回形式, 0-属性/1-文件
                    .ResultDeliverStyle = lngRight / SCALEK
                    
                Case PARA_CONCURRENTQTY
                    '同时切割的数量
                    .ConcurrentQty = lngRight / SCALEK
                
                Case PARA_CONCURRENTDECREASE
                    '是否自动调整同时切割的数量
                    .ConcurrentDecrease = CBool(lngRight / SCALEK)
                    
                Case PARA_CONCURRENTOFFCUT
                    '当剩余料头长度大于此值时自动调整同时切割的根数
                    .ConcurrentOffcut = lngRight
                
                Case PARA_IDENTIFIERENABLED
                    '是否启用标识
                    .IdentifierEnabled = CBool(lngRight / SCALEK)
                
                Case Else
                    '不支持的参数
                    
            End Select

        End With

    Else
        '没有 = 号
        AddOneParameter = "Invalid parameter [" & strParameter & "]"
    End If

    On Error GoTo 0
    Exit Function
    
ErrorMsg:
    AddOneParameter = "AddOneParameter: " & Err.Description
    On Error GoTo 0

End Function

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       Cutter1Da
' Procedure  :       InitParameter
' Description:       优化参数初始化函数
' Created by :       l.x.q
' Machine    :       LXQING
' Date-Time  :       2004-6-17-1:53:50
'
' Parameters :
'--------------------------------------------------------------------------------
'</CSCM>
Public Sub InitParameter(ByRef udtPara As OptimumParameter)

    With udtPara
        .CuttingWaste = 5 * SCALEK
        .HeadPreserve = 0 * SCALEK
        .TailPreserve = 0 * SCALEK
        
        .OffcutPreserve = 1200 * SCALEK
        .OffcutWaste = 300 * SCALEK
        .OffcutMaxWaste = 300 * SCALEK
        .OffcutLimited = False
        
        .OffcutFirst = False
        
        .LongFirst = True
        
        .MaxSizeQty = MAX_SIZEQTY
        
        .TCuttingStyle = False
        .ProfileWidth = 0 * SCALEK
        
        .FindRawLength = False
        .FindRawLimited = 10
        .FindRawLower = 4000 * SCALEK
        .FindRawUpper = 7000 * SCALEK
        
        .ConcurrentQty = 1
        .ConcurrentOffcut = 300 * SCALEK
        .ConcurrentDecrease = False
        
        .ParentHwnd = 0
        
        .OptimumStyle = 2
        
        .ParaDeliverStyle = 0
        
        .ResultDeliverStyle = 0
        
        .IdentifierEnabled = False
        
        .DataSource = 0
    End With

End Sub

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       Cutter1Da
' Procedure  :       String2Array
' Description:       将字符串转换为数组的函数
' Created by :       l.x.q
' Machine    :       LXQING
' Date-Time  :       2004-6-16-23:36:11
'
' Parameters :       strValue
'                    nScale
'--------------------------------------------------------------------------------
'</CSCM>
Private Function String2Array( _
       ByVal strValue As String, _
       ByRef Values() As String) As Long
    
    Dim lngPos As Long
    Dim lngLen As Long
    
    On Error GoTo ErrorMsg
    Err.Clear
    '初始化及参数有效性判断
    Erase Values
    strValue = Trim$(strValue)
    If Len(strValue) = 0 Then Exit Function
    
    '计算数组的长度
    lngLen = 1
    lngPos = InStr(strValue, ",")
    Do While lngPos
        lngLen = lngLen + 1
        lngPos = InStr(lngPos + 1, strValue, ",")
    Loop

    ReDim Values(1 To lngLen)
        
    '读取值到数组
    lngLen = 1
    Do While Len(strValue)
        lngPos = InStr(strValue, ",")
        If lngPos Then
            Values(lngLen) = Trim$(Left$(strValue, lngPos - 1))
            strValue = Mid$(strValue, lngPos + 1)
        Else
            Values(lngLen) = Trim$(strValue)
            strValue = ""
        End If

        lngLen = lngLen + 1
    Loop

    String2Array = lngLen - 1
    On Error GoTo 0
    Exit Function
    
ErrorMsg:
    String2Array = -1
    On Error GoTo 0
    
End Function

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       Cutter1Da
' Procedure  :       IsNumber
' Description:       判断指定的字符串是否为数字
' Created by :       l.x.q
' Machine    :       LXQING
' Date-Time  :       2004-6-16-23:41:41
'
' Parameters :       strValue
'--------------------------------------------------------------------------------
'</CSCM>
Private Function IsNumber(ByVal strValue As String) As Boolean

    strValue = Trim$(strValue)

    If Len(strValue) Then
        IsNumber = IsNumeric(strValue)
    Else
        IsNumber = False
    End If

End Function
