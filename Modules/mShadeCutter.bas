Attribute VB_Name = "mShadeCutter"
Option Explicit

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       Cutter1Da
' Procedure  :       SearchBestFirst
' Description:       最佳优先算法
' Created by :       l.x.q
' Machine    :       LXQING
' Date-Time  :       2004-7-3-10:45:10
'
' Parameters :
'--------------------------------------------------------------------------------
'</CSCM>
Public Function SearchBestFirst( _
       ByRef arrPart() As Part, _
       ByRef arrRawPart() As Part, _
       ByRef arrSolution() As Solution, _
       ByRef nPartQty As Long, _
       ByRef nRawPartQty As Long, _
       ByRef nSolutionQty As Long, _
       ByRef udtPara As OptimumParameter) As String

    Dim arrUsablePart(1 To LEN_PART) As Part
    Dim arrTempPart(1 To LEN_PART) As Part
    Dim arrTempRawPart(1 To LEN_PART) As Part
    Dim arrMinSolution(1 To LEN_SOLUTION) As Solution
    Dim arrOffcutSolution() As Solution
    Dim arrRawLengthSolution() As Solution
    Dim arrCircle() As Long
    Dim udtSolution As Solution
    Dim lngMinSolutionQty As Long
    Dim lngOffcutSolutionQty As Long
    Dim lngRawLengthSolutionQty As Long
    Dim lngRawIndex As Long
    Dim lngUsedTotal As Long
    Dim lngMinUsedTotal As Long
    Dim lngCount As Long
    Dim lngFind As Long
    Dim lngUsed As Long
    Dim lngOffcutStep As Long
    Dim lngOffcutLimited As Long
    Dim lngCircleCount As Long
    Dim lngConcurrentQty As Long
    Dim blnSolutionSuitable As Boolean
    Const SEGMENT_Z As Long = 10
    Const SEGMENT_A As Long = 100
    Const SEGMENT_B As Long = 300
    Const SEGMENT_C As Long = 800
    Dim STEP_Z As Long  '=1
    Dim STEP_A As Long  '= 5
    Dim STEP_B As Long  '= 10
    Dim STEP_C As Long  '= 50
    
    On Error GoTo ErrorMsg
    Err.Clear
    '初始化
    ReDim arrSolution(1 To LEN_SOLUTION)
    
    '取得整料长度(数量无限制)
    lngRawIndex = 0
    For lngCount = 1 To nRawPartQty
        If arrRawPart(lngCount).Quantity = 0 Then
            lngRawIndex = lngCount
            Exit For
        End If

    Next
    
    '取得数据
    For lngCount = 1 To nPartQty
        arrUsablePart(lngCount) = arrPart(lngCount)
    Next
    
    '定尺优化
    If udtPara.FindRawLength Then
        SearchBestFirst = SearchRawLength(arrPart, arrRawPart, arrRawLengthSolution, nPartQty, nRawPartQty, lngRawLengthSolutionQty, lngRawIndex, udtPara)
        If Len(SearchBestFirst) Then GoTo ErrorMsg
        
        For lngCount = 1 To lngRawLengthSolutionQty
            With arrRawLengthSolution(lngCount)
                For lngFind = 1 To .RealSizeQty
                    arrUsablePart(.Index(lngFind)).Quantity = arrUsablePart(.Index(lngFind)).Quantity - .Quantity(lngFind) * .RawQuantity
                Next

            End With

        Next

    End If
    
    '余料优先
    If udtPara.OffcutFirst Then
        SearchBestFirst = SearchOffcutFirst(arrUsablePart, arrRawPart, arrOffcutSolution, nPartQty, nRawPartQty, lngOffcutSolutionQty, udtPara)
        If Len(SearchBestFirst) Then GoTo ErrorMsg

        For lngCount = 1 To lngOffcutSolutionQty
            With arrOffcutSolution(lngCount)
                For lngFind = 1 To .RealSizeQty
                    arrUsablePart(.Index(lngFind)).Quantity = arrUsablePart(.Index(lngFind)).Quantity - .Quantity(lngFind) * .RawQuantity
                Next

            End With

        Next

    End If
    
    '判断是否存在整料(数量无限制)
    If lngRawIndex <= 0 Then
        '判断是否还有产品未被切割
        For lngCount = 1 To LEN_PART
            If arrPart(lngCount).Quantity > 0 Then
                SearchBestFirst = "系统提供的原料不能完成所需的产品的切割要求"
                Exit For
            End If

        Next

        Exit Function
    End If
    
    '优化初始化
    lngMinUsedTotal = 2147483647
    If udtPara.OffcutLimited Then
        If udtPara.OffcutWaste > SEGMENT_C * SCALEK Then
            lngOffcutLimited = SEGMENT_C * SCALEK
        Else
            lngOffcutLimited = udtPara.OffcutWaste
        End If

    Else
        lngOffcutLimited = SEGMENT_C * SCALEK
    End If

    If udtPara.ConcurrentQty >= 2 Then
        STEP_Z = 25
        STEP_A = 50
        STEP_B = 100
        STEP_C = 200
    Else
        STEP_Z = 1
        STEP_A = 5
        STEP_B = 10
        STEP_C = 50
    End If
    
    If lngOffcutLimited <= SEGMENT_Z * SCALEK Then
        '0 到 SEGMENT_Z
        lngCircleCount = Int(lngOffcutLimited / STEP_Z / SCALEK)
        
        ReDim arrCircle(0 To lngCircleCount)
        For lngCount = 1 To lngCircleCount
            arrCircle(lngCount) = lngCount * STEP_Z * SCALEK
        Next
        
    ElseIf lngOffcutLimited <= SEGMENT_A * SCALEK Then
        'SEGMENT_Z 到 SEGMENT_A
        lngCircleCount = SEGMENT_Z / STEP_Z + _
           Int((lngOffcutLimited - SEGMENT_Z * SCALEK) / STEP_A / SCALEK)
           
        ReDim arrCircle(0 To lngCircleCount)
        For lngCount = 1 To lngCircleCount
            If lngCount <= SEGMENT_Z / STEP_Z Then
                arrCircle(lngCount) = lngCount * STEP_Z * SCALEK
            Else
                arrCircle(lngCount) = SEGMENT_Z * SCALEK + _
                   (lngCount - SEGMENT_Z / STEP_Z) * STEP_A * SCALEK
            End If

        Next

    ElseIf lngOffcutLimited <= SEGMENT_B * SCALEK Then
        'SEGMENT_A 到 SEGMENT_B
        lngCircleCount = SEGMENT_Z / STEP_Z + (SEGMENT_A - SEGMENT_Z) / STEP_A + _
           Int((lngOffcutLimited - SEGMENT_A * SCALEK) / STEP_B / SCALEK)
            
        ReDim arrCircle(0 To lngCircleCount)
        For lngCount = 1 To lngCircleCount
            If lngCount <= SEGMENT_Z / STEP_Z Then
                arrCircle(lngCount) = lngCount * STEP_Z * SCALEK
            ElseIf lngCount <= SEGMENT_Z / STEP_Z + SEGMENT_A / STEP_A Then
                arrCircle(lngCount) = SEGMENT_Z * SCALEK + _
                   (lngCount - SEGMENT_Z / STEP_Z) * STEP_A * SCALEK
            Else
                arrCircle(lngCount) = SEGMENT_A * SCALEK + _
                   (lngCount - SEGMENT_Z / STEP_Z - (SEGMENT_A - SEGMENT_Z) / STEP_A) * STEP_B * SCALEK
            End If

        Next

    Else
        'SEGMENT_B 到 SEGMENT_C
        lngCircleCount = SEGMENT_Z / STEP_Z + (SEGMENT_A - SEGMENT_Z) / STEP_A + (SEGMENT_B - SEGMENT_A) / STEP_B + _
           Int((lngOffcutLimited - SEGMENT_B * SCALEK) / STEP_C / SCALEK)
           
        ReDim arrCircle(0 To lngCircleCount)
        For lngCount = 1 To lngCircleCount
            If lngCount <= SEGMENT_Z / STEP_Z Then
                arrCircle(lngCount) = lngCount * STEP_Z * SCALEK
            ElseIf lngCount <= SEGMENT_Z / STEP_Z + (SEGMENT_A - SEGMENT_Z) / STEP_A Then
                arrCircle(lngCount) = SEGMENT_Z * SCALEK + _
                   (lngCount - SEGMENT_Z / STEP_Z) * STEP_A * SCALEK
            ElseIf lngCount <= SEGMENT_Z / STEP_Z + (SEGMENT_A - SEGMENT_Z) / STEP_A + (SEGMENT_B - SEGMENT_A) / STEP_B Then
                arrCircle(lngCount) = SEGMENT_A * SCALEK + _
                   (lngCount - SEGMENT_Z / STEP_Z - (SEGMENT_A - SEGMENT_Z) / STEP_A) * STEP_B * SCALEK
            Else
                arrCircle(lngCount) = SEGMENT_B * SCALEK + _
                   (lngCount - SEGMENT_Z / STEP_Z - (SEGMENT_A - SEGMENT_Z) / STEP_A - (SEGMENT_B - SEGMENT_A) / STEP_B) * STEP_C * SCALEK
            End If

        Next

    End If
    
    '循环指定废料的长度进行优化搜索
    For lngOffcutStep = 0 To lngCircleCount
        '初始化
        nSolutionQty = 0
        lngUsedTotal = 0
        
        '取得同时切割的根数
        lngConcurrentQty = udtPara.ConcurrentQty
        
        For lngCount = 1 To nPartQty
            arrTempPart(lngCount) = arrUsablePart(lngCount)
        Next
        For lngCount = 1 To nRawPartQty
            arrTempRawPart(lngCount) = arrRawPart(lngCount)
        Next
        
        Do
            '判断是否存在没有被使用的型材段
            For lngCount = 1 To nPartQty
                If arrTempPart(lngCount).Quantity Then
                    Exit For
                End If

            Next
                        
            If lngCount <= nPartQty Then
                '存在, 继续优化
                udtSolution = GenerateBestFirstSolution(arrTempPart, udtPara, lngUsed, nPartQty, nRawPartQty, arrTempRawPart(lngRawIndex).Length, lngConcurrentQty, arrCircle(lngOffcutStep))
                
                If lngUsed <= 0 Then
                    '使用数量为零
                    blnSolutionSuitable = False
                    '调整同时切割的数量
                    If lngConcurrentQty > 1 Then
                        lngConcurrentQty = IIf(lngConcurrentQty > 2, lngConcurrentQty - 2, 1)
                    Else
                        SearchBestFirst = "存在无法用整料 [" & arrRawPart(lngRawIndex).Length / SCALEK & "/" & arrTempPart(lngCount).Length / SCALEK & "." & arrTempPart(lngCount).Quantity & "] 切割的型材段"
                        GoTo ErrorMsg
                    End If
                    
                ElseIf lngConcurrentQty > 1 Then
                    '同时切割的根数大于 1
                    If udtPara.ConcurrentDecrease Then
                        '允许自动减少同时切割的数量
                        If udtSolution.Offcut > udtPara.ConcurrentOffcut Then
                            '剩余料头大于设定值
                            blnSolutionSuitable = False
                            '调整同时切割的根数
                            lngConcurrentQty = IIf(lngConcurrentQty > 2, lngConcurrentQty - 2, 1)
                        Else
                            '剩余料头小于设定值
                            blnSolutionSuitable = True
                        End If

                    Else
                        '不允许自动减少同时切割的数量
                        blnSolutionSuitable = True
                    End If
                    
                Else
                    '一次只切割一根
                    blnSolutionSuitable = True
                End If
                
                If blnSolutionSuitable Then
                    '当前找到的方案可行
                    udtSolution.RawIndex = lngRawIndex
                    udtSolution.ConcurrentQty = lngConcurrentQty
                    udtSolution.RawQuantity = lngUsed
                
                    '添加方案到数组
                    nSolutionQty = nSolutionQty + 1
                    arrSolution(nSolutionQty) = udtSolution
            
                    '从型材段数组中删除方案使用的方案
                    For lngCount = 1 To udtSolution.RealSizeQty
                        arrTempPart(udtSolution.Index(lngCount)).Quantity = arrTempPart(udtSolution.Index(lngCount)).Quantity - udtSolution.Quantity(lngCount) * lngUsed
                        Debug.Assert arrTempPart(udtSolution.Index(lngCount)).Quantity >= 0
                    Next

                    lngUsedTotal = lngUsedTotal + lngUsed
                End If

            Else
                '不存在, 优化中止
                Exit Do
            End If

        Loop While True
        
        '搜索到更好的方案组
        If lngUsedTotal < lngMinUsedTotal Then
            lngMinSolutionQty = nSolutionQty
            lngMinUsedTotal = lngUsedTotal
            For lngCount = 1 To LEN_SOLUTION
                arrMinSolution(lngCount) = arrSolution(lngCount)
            Next

        End If

    Next
    
    '返回最优的方案组
    For lngCount = 1 To lngRawLengthSolutionQty
        arrSolution(lngCount) = arrRawLengthSolution(lngCount)
    Next
    
    For lngCount = 1 To lngOffcutSolutionQty
        arrSolution(lngRawLengthSolutionQty + lngCount) = arrOffcutSolution(lngCount)
    Next

    For lngCount = 1 To lngMinSolutionQty
        arrSolution(lngRawLengthSolutionQty + lngOffcutSolutionQty + lngCount) = arrMinSolution(lngCount)
    Next

    nSolutionQty = lngRawLengthSolutionQty + lngMinSolutionQty + lngOffcutSolutionQty
    
    '删除数组
    Erase arrTempPart
    Erase arrTempRawPart
    Erase arrMinSolution
    Erase arrOffcutSolution
    
    On Error GoTo 0
    Exit Function

ErrorMsg:
    '删除数组
    Erase arrTempPart
    Erase arrTempRawPart
    Erase arrMinSolution
    Erase arrOffcutSolution
    If Len(SearchBestFirst) = 0 Then
        SearchBestFirst = "SearchBestFirst: " & Err.Description
    End If

    On Error GoTo 0

End Function
            
'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       Cutter1Da
' Procedure  :       SearchTimeFirst
' Description:       快速优化算法
' Created by :       l.x.q
' Machine    :       LXQING
' Date-Time  :       2005-1-24-14:13:32
'
' Parameters :       arrRawPart()
'                    arrSolution()
'                    nPartQty
'                    nRawPartQty
'                    nSolutionQty
'                    udtPara
'--------------------------------------------------------------------------------
'</CSCM>
Public Function SearchTimeFirst( _
       ByRef arrPart() As Part, _
       ByRef arrRawPart() As Part, _
       ByRef arrSolution() As Solution, _
       ByRef nPartQty As Long, _
       ByRef nRawPartQty As Long, _
       ByRef nSolutionQty As Long, _
       ByRef udtPara As OptimumParameter) As String

    Dim arrTempPart(1 To LEN_PART) As Part
    Dim udtSolution As Solution
    Dim lngRawIndex As Long
    Dim lngCount As Long
    Dim lngFind As Long
    Dim lngUsed As Long
    Dim lngOffcutWaste As Long
    
    On Error GoTo ErrorMsg
    Err.Clear
    '初始化
    ReDim arrSolution(1 To LEN_SOLUTION)
    
    '取得整料长度(数量无限制)
    lngRawIndex = 0
    For lngCount = 1 To nRawPartQty
        If arrRawPart(lngCount).Quantity = 0 Then
            lngRawIndex = lngCount
            Exit For
        End If

    Next
    
    '余料优先
    For lngCount = 1 To nPartQty
        arrTempPart(lngCount) = arrPart(lngCount)
    Next

    If udtPara.OffcutFirst Then
        SearchTimeFirst = SearchOffcutFirst(arrPart, arrRawPart, arrSolution, nPartQty, nRawPartQty, nSolutionQty, udtPara)
        If Len(SearchTimeFirst) Then Exit Function

        For lngCount = 1 To nSolutionQty
            With arrSolution(lngCount)
                For lngFind = 1 To .RealSizeQty
                    arrTempPart(.Index(lngFind)).Quantity = arrTempPart(.Index(lngFind)).Quantity - .Quantity(lngFind) * .RawQuantity
                Next

            End With

        Next

    End If
    
    '判断是否存在整料(数量无限制)
    If lngRawIndex <= 0 Then
        '判断是否还有产品未被切割
        For lngCount = 1 To LEN_PART
            If arrTempPart(lngCount).Quantity > 0 Then
                SearchTimeFirst = "系统提供的原料不能完成所需的产品的切割要求"
                Exit For
            End If

        Next

        Exit Function
    End If
        
    With udtPara
        If .OffcutLimited Then
            If .OffcutWaste < 100 * SCALEK Then
                lngOffcutWaste = .OffcutWaste
            Else
                lngOffcutWaste = 100 * SCALEK
            End If

        Else
            lngOffcutWaste = 100 * SCALEK
        End If

    End With
    
    '查找方案
    Do
        '判断是否存在没有被使用的型材段
        For lngCount = 1 To nPartQty
            If arrTempPart(lngCount).Quantity Then
                Exit For
            End If

        Next

        If lngCount <= nPartQty Then
            '存在, 继续优化
            'DoEvents

            udtSolution = GenerateBestFirstSolution(arrTempPart, udtPara, lngUsed, nPartQty, nRawPartQty, arrRawPart(lngRawIndex).Length, 1, lngOffcutWaste)
            udtSolution.RawIndex = 1
            udtSolution.RawQuantity = lngUsed
            udtSolution.ConcurrentQty = 1
            
            '添加方案到数组
            nSolutionQty = nSolutionQty + 1
            arrSolution(nSolutionQty) = udtSolution
            
            '从型材段数组中删除方案使用的方案
            For lngCount = 1 To udtSolution.RealSizeQty
                arrTempPart(udtSolution.Index(lngCount)).Quantity = arrTempPart(udtSolution.Index(lngCount)).Quantity - udtSolution.Quantity(lngCount) * lngUsed
                Debug.Assert arrTempPart(udtSolution.Index(lngCount)).Quantity >= 0
            Next

        Else
            '不存在, 优化中止
            Exit Do
        End If

    Loop While True
            
    '删除数组
    Erase arrTempPart
    
    On Error GoTo 0
    Exit Function

ErrorMsg:
    '删除数组
    Erase arrTempPart
    SearchTimeFirst = "SearchTimeFirst: " & Err.Description
    On Error GoTo 0

End Function

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       Cutter1Da
' Procedure  :       SearchOffcutFirst
' Description:       余料优化函数
' Created by :       l.x.q
' Machine    :       LXQING
' Date-Time  :       2005-1-11-22:13:48
'
' Parameters :       arrRawPart()
'                    arrOffcutSolution()
'                    nPartQty
'                    nRawPartQty
'                    nOffcutSolutionQty
'                    udtPara
'--------------------------------------------------------------------------------
'</CSCM>
Public Function SearchOffcutFirst( _
       ByRef arrPart() As Part, _
       ByRef arrRawPart() As Part, _
       ByRef arrOffcutSolution() As Solution, _
       ByRef nPartQty As Long, _
       ByRef nRawPartQty As Long, _
       ByRef nOffcutSolutionQty As Long, _
       ByRef udtPara As OptimumParameter) As String

    Dim arrTempPart(1 To LEN_PART) As Part
    Dim arrTempRawPart(1 To LEN_PART) As Part
    Dim udtSolution As Solution
    Dim lngRawLength As Long
    Dim lngRawCount As Long
    Dim lngCount As Long
    Dim lngUsed As Long
    Dim lngConcurrentQty As Long
    Dim lngOffcutBackup As Long
    Dim blnOffcutLimitedBackup As Boolean
    
    On Error GoTo ErrorMsg
    Err.Clear
    '初始化
    ReDim arrOffcutSolution(1 To LEN_SOLUTION)
    For lngCount = 1 To nPartQty
        arrTempPart(lngCount) = arrPart(lngCount)
    Next
    For lngCount = 1 To nRawPartQty
        arrTempRawPart(lngCount) = arrRawPart(lngCount)
    Next
    
    With udtPara
        lngOffcutBackup = .OffcutWaste
        .OffcutWaste = .OffcutMaxWaste
        blnOffcutLimitedBackup = .OffcutLimited
        .OffcutLimited = False
    End With

    For lngRawCount = nRawPartQty To 1 Step -1
        Do While arrTempRawPart(lngRawCount).Quantity > 0
            '判断是否存在没有被使用的型材段
            For lngCount = 1 To nPartQty
                If arrTempPart(lngCount).Quantity Then
                    Exit For
                End If

            Next

            If lngCount <= nPartQty Then
                '存在, 继续优化
                'DoEvents

                udtSolution = GenerateBestFirstSolution(arrTempPart, udtPara, lngUsed, nPartQty, nRawPartQty, arrTempRawPart(lngRawCount).Length, 1, udtPara.OffcutMaxWaste)
                With udtSolution
                    If .Offcut <= udtPara.OffcutWaste And lngUsed > 0 Then
                        '料头满足要求
                        .RawIndex = lngRawCount
                        If lngUsed > arrTempRawPart(lngRawCount).Quantity Then
                            lngUsed = arrTempRawPart(lngRawCount).Quantity
                        End If

                        '从型材段数组中删除方案使用的方案
                        For lngCount = 1 To .RealSizeQty
                            arrTempPart(.Index(lngCount)).Quantity = arrTempPart(.Index(lngCount)).Quantity - .Quantity(lngCount) * lngUsed
                            Debug.Assert arrTempPart(udtSolution.Index(lngCount)).Quantity >= 0
                        Next
                        
                        '减少原料(作为余料)的数量
                        arrTempRawPart(lngRawCount).Quantity = arrTempRawPart(lngRawCount).Quantity - lngUsed

                        lngConcurrentQty = udtPara.ConcurrentQty
                        Do While lngUsed > 0
                            If lngUsed Mod lngConcurrentQty Then
                                '有余数
                                If lngUsed > lngConcurrentQty Then
                                    .ConcurrentQty = lngConcurrentQty
                                    .RawQuantity = lngUsed - lngUsed Mod lngConcurrentQty

                                    '添加方案到数组
                                    nOffcutSolutionQty = nOffcutSolutionQty + 1
                                    arrOffcutSolution(nOffcutSolutionQty) = udtSolution
                                
                                    '修改需求数量
                                    lngUsed = lngUsed Mod lngConcurrentQty
                                End If
                                
                                '修改同时切割根数
                                lngConcurrentQty = IIf(lngConcurrentQty > 2, lngConcurrentQty - 2, 1)
                                
                            Else
                                '没有余数
                                .ConcurrentQty = lngConcurrentQty
                                .RawQuantity = lngUsed
                                
                                '添加方案到数组
                                nOffcutSolutionQty = nOffcutSolutionQty + 1
                                arrOffcutSolution(nOffcutSolutionQty) = udtSolution
                                
                                '修改需求数量
                                lngUsed = 0
                            End If

                        Loop

                    Else
                        '料头不满足要求
                        Exit Do
                    End If

                End With

            Else
                '不存在, 优化中止
                Exit Do
            End If

        Loop

    Next

    '恢复设置
    With udtPara
        .OffcutWaste = lngOffcutBackup
        .OffcutLimited = blnOffcutLimitedBackup
    End With
    
    '删除数组
    Erase arrTempPart
    Erase arrTempRawPart
    
    On Error GoTo 0
    Exit Function

ErrorMsg:
    '恢复设置
    With udtPara
        .OffcutWaste = lngOffcutBackup
        .OffcutLimited = blnOffcutLimitedBackup
    End With

    SearchOffcutFirst = "SearchOffcutFirst: " & Err.Description
    On Error GoTo 0

End Function

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       Cutter1Da
' Procedure  :       SearchRawLength
' Description:       定尺优化
' Created by :       l.x.q
' Machine    :       LXQING
' Date-Time  :       2005-1-30-16:52:36
'
' Parameters :       arrRawPart()
'                    arrSolution()
'                    nPartQty
'                    nRawPartQty
'                    nSolutionQty
'                    udtPara
'--------------------------------------------------------------------------------
'</CSCM>
Public Function SearchRawLength( _
       ByRef arrPart() As Part, _
       ByRef arrRawPart() As Part, _
       ByRef arrSolution() As Solution, _
       ByRef nPartQty As Long, _
       ByRef nRawPartQty As Long, _
       ByRef nSolutionQty As Long, _
       ByRef nRawIndex As Long, _
       ByRef udtPara As OptimumParameter) As String

    Dim udtSolution As Solution
    Dim lngRawLength As Long
    Dim lngOrderLength As Long
    Dim lngCount As Long
    Dim lngRepeat As Long
    Dim lngConcurrentQty As Long
    Dim lngUsed As Long
    
    On Error GoTo ErrorMsg
    Err.Clear
    '初始化
    ReDim arrSolution(1 To LEN_SOLUTION)
    nSolutionQty = 0
    
    For lngCount = 1 To nPartQty
        With udtPara
            lngConcurrentQty = .ConcurrentQty
            If .HeadPreserve Then
                lngRawLength = .HeadPreserve + .CuttingWaste
            Else
                lngRawLength = 0
            End If

            If .TailPreserve Then
                lngRawLength = lngRawLength + .TailPreserve + .CuttingWaste
            End If
            
            lngRepeat = 0
            Do While lngRepeat <= arrPart(lngCount).Quantity
                lngRepeat = lngRepeat + 1
                lngRawLength = lngRawLength + arrPart(lngCount).Length + IIf(lngRepeat > 1, .CuttingWaste, 0)
                If lngRawLength >= .FindRawLower Then
                    Exit Do
                End If

            Loop

            If lngRawLength >= .FindRawLower And lngRawLength <= .FindRawUpper Then
                If Int(arrPart(lngCount).Quantity / lngRepeat) >= .FindRawLimited Then
                    '增加方案
                    If lngRawLength Mod SCALEK * 10 Then
                        lngOrderLength = (Int(lngRawLength / SCALEK / 10) + 1) * SCALEK * 10
                    Else
                        lngOrderLength = lngRawLength
                    End If
                    
                    With udtSolution
                        .Index(1) = lngCount
                        .Quantity(1) = lngRepeat
                        .Offcut = 0
                        .RealSizeQty = 1
                        .RawIndex = nRawIndex
                        .RawLength = lngOrderLength
                        .Offcut = lngOrderLength - lngRawLength
                    
                        lngUsed = Int(arrPart(lngCount).Quantity / lngRepeat)
                        Do While lngUsed > 0
                            If lngUsed Mod lngConcurrentQty Then
                                '有余数
                                If lngUsed > lngConcurrentQty Then
                                    .ConcurrentQty = lngConcurrentQty
                                    .RawQuantity = lngUsed - lngUsed Mod lngConcurrentQty

                                    '添加方案到数组
                                    nSolutionQty = nSolutionQty + 1
                                    arrSolution(nSolutionQty) = udtSolution
                                
                                    '修改需求数量
                                    lngUsed = lngUsed Mod lngConcurrentQty
                                End If
                                
                                '修改同时切割根数
                                lngConcurrentQty = IIf(lngConcurrentQty > 2, lngConcurrentQty - 2, 1)
                                
                            Else
                                '没有余数
                                .ConcurrentQty = lngConcurrentQty
                                .RawQuantity = lngUsed
                                
                                '添加方案到数组
                                nSolutionQty = nSolutionQty + 1
                                arrSolution(nSolutionQty) = udtSolution
                                
                                '修改需求数量
                                lngUsed = 0
                            End If

                        Loop

                    End With

                End If
                
            End If

        End With

    Next
    
    On Error GoTo 0
    Exit Function

ErrorMsg:
    SearchRawLength = "SearchRawLength: " & Err.Description
    On Error GoTo 0

End Function

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       Cutter1Da
' Procedure  :       SearchSimulateHand
' Description:       模拟人工优化法
' Created by :       l.x.q
' Machine    :       LXQING
' Date-Time  :       2004-7-3-10:45:36
'
' Parameters :
'--------------------------------------------------------------------------------
'</CSCM>
Public Function SearchSimulateHand() As String

    SearchSimulateHand = "This algorithm is preserved for the future"
    
End Function

'<CSCM>
'--------------------------------------------------------------------------------
' Project    :       Cutter1Da
' Procedure  :       GenerateBestFirstSolution
' Description:       生成模拟人工优化的方案
' Created by :       l.x.q
' Machine    :       LXQING
' Date-Time  :       2004-7-6-15:44:02
'
' Parameters :
'--------------------------------------------------------------------------------
'</CSCM>
Private Function GenerateBestFirstSolution( _
       ByRef arrPart() As Part, _
       ByRef udtPara As OptimumParameter, _
       ByRef nMaxSolutionQty As Long, _
       ByVal nPartQty As Long, _
       ByVal nRawPartQty As Long, _
       ByVal nRawLength As Long, _
       ByVal nConcurrentQty As Long, _
       ByVal nWaste As Long) As Solution

    Dim udtSolution As Solution
    Dim lngOffcut As Long
    Dim lngFind As Long
    Dim lngCount As Long
    Dim lngUsed As Long
    Dim lngSolutionQty As Long
    Dim lngMinLength As Long
    Dim lngMinOffcut As Long
    Dim lngLimitedSizeQty As Long
    Dim lngRealOffcut As Long
    Dim blnOffcutSuitable As Boolean
    
    On Error GoTo ErrorMsg
    Err.Clear
    '计算型材的可用长度
    With udtPara
        If .HeadPreserve > 0 Then
            '料首保留
            lngOffcut = nRawLength - (.HeadPreserve + .CuttingWaste)
        Else
            '料首不保留
            lngOffcut = nRawLength
        End If

        If .TailPreserve > 0 Then
            '料尾保留
            lngOffcut = lngOffcut - (.TailPreserve + .CuttingWaste)
        Else
            '料尾不保留

        End If
        
        If .MaxSizeQty <= 0 Or .MaxSizeQty > MAX_SIZEQTY Then
            lngLimitedSizeQty = MAX_SIZEQTY
        Else
            lngLimitedSizeQty = .MaxSizeQty
        End If

    End With

    '设置最小尾料长度
    lngMinOffcut = lngOffcut
    nMaxSolutionQty = 0

    '设置最小型材段长度
    lngMinLength = nRawLength / 10

    '优化开始
    For lngCount = 1 To nPartQty
        'DoEvents
        With arrPart(lngCount)
            If .Quantity > 0 Then
                If lngOffcut >= .Length Then
                    If udtSolution.RealSizeQty < lngLimitedSizeQty Then
                        '满足三个条件：
                        '   1.产品的数量大于零
                        '   2.剩余的料头足够长
                        '   3.允许切割其他尺寸
                        '指定序号的型材段使用数量加
                        lngUsed = Int((lngOffcut + udtPara.CuttingWaste) / (.Length + udtPara.CuttingWaste))
                        If lngUsed > .Quantity Then
                            lngUsed = .Quantity
                        End If

                        blnOffcutSuitable = True
                
                        If udtPara.OffcutLimited Then
                            '限制尾料长度
                            Do While lngUsed > 0
                                If udtPara.TailPreserve > 0 Then
                                    lngRealOffcut = lngOffcut - (.Length + udtPara.CuttingWaste) * lngUsed + udtPara.CuttingWaste + udtPara.TailPreserve
                                Else
                                    lngRealOffcut = lngOffcut - (.Length + udtPara.CuttingWaste) * lngUsed
                                End If
                       
                                If lngRealOffcut < udtPara.OffcutWaste Or lngRealOffcut > udtPara.OffcutPreserve Then
                                    blnOffcutSuitable = True
                                    Exit Do
                                Else
                                    blnOffcutSuitable = False
                                    lngUsed = lngUsed - 1
                                End If
                        
                            Loop

                            If blnOffcutSuitable Then
                                If lngRealOffcut >= udtPara.OffcutWaste And lngRealOffcut <= udtPara.OffcutPreserve Then
                                    blnOffcutSuitable = False
                                End If

                            End If

                        End If
                
                        If blnOffcutSuitable And lngUsed > 0 Then
                            With udtSolution
                                .RealSizeQty = .RealSizeQty + 1
                                .Index(.RealSizeQty) = lngCount
                                .Quantity(.RealSizeQty) = lngUsed
                            End With

                            '型材段数量减
                            .Quantity = .Quantity - lngUsed

                            '调整型材的可用长度
                            lngOffcut = lngOffcut - (.Length + udtPara.CuttingWaste) * lngUsed

                            '设置断言
                            Debug.Assert lngOffcut >= -udtPara.CuttingWaste
                        End If

                    End If

                End If

            End If

            If lngCount = nPartQty Then
                '最后一个型材段, 将方案增加到数组
                If udtPara.TailPreserve > 0 Then
                    '保留料尾
                    udtSolution.Offcut = lngOffcut + udtPara.CuttingWaste
                Else
                    '不保留料尾
                    udtSolution.Offcut = lngOffcut
                End If

                '计算本方案的最大使用数量
                lngSolutionQty = 2147483647
                With udtSolution
                    For lngFind = 1 To .RealSizeQty
                        If Int((arrPart(.Index(lngFind)).Quantity + .Quantity(lngFind)) / .Quantity(lngFind)) < lngSolutionQty Then
                            lngSolutionQty = Int((arrPart(.Index(lngFind)).Quantity + .Quantity(lngFind)) / .Quantity(lngFind))
                            Debug.Assert lngSolutionQty > 0
                        End If

                    Next

                End With
                
                If lngSolutionQty <> 2147483647 And lngSolutionQty >= nConcurrentQty Then
                    '最大使用数量必须大于等于同时切割的数量
                    lngSolutionQty = lngSolutionQty - lngSolutionQty Mod nConcurrentQty
                    
                    If lngOffcut <= nWaste Then
                        '余料在废料范围内
                        If udtPara.LongFirst Then
                            '结束循环
                            GenerateBestFirstSolution = udtSolution
                            lngMinOffcut = lngOffcut
                            nMaxSolutionQty = lngSolutionQty
                            With udtSolution
                                For lngFind = 1 To .RealSizeQty
                                    arrPart(.Index(lngFind)).Quantity = arrPart(.Index(lngFind)).Quantity + .Quantity(lngFind)
                                Next

                            End With
                        
                            Exit For

                        Else
                            If lngSolutionQty > nMaxSolutionQty Then
                                '找到比当前方案更优的方案(可切割的数量更多)
                                GenerateBestFirstSolution = udtSolution
                                lngMinOffcut = lngOffcut
                                nMaxSolutionQty = lngSolutionQty
                            End If

                        End If

                    Else
                        '余料在废料范围外
                        If lngMinOffcut > nWaste Then
                            '已经找到的方案的料头在余料范围外
                            If lngOffcut < lngMinOffcut Then
                                '比当前最优方案更优(料头更短)
                                GenerateBestFirstSolution = udtSolution
                                lngMinOffcut = lngOffcut
                                nMaxSolutionQty = lngSolutionQty
                            End If

                        End If

                    End If

                End If
                
                '然后回溯一个上一型材段
                With udtSolution
                    If .RealSizeQty > 0 Then
                        If .Index(.RealSizeQty) = nPartQty Then
                            '本方案的最后一个尺寸使用的是产品数组的最后一项
                            lngOffcut = lngOffcut + (arrPart(.Index(.RealSizeQty)).Length + udtPara.CuttingWaste) * .Quantity(.RealSizeQty)
                            arrPart(nPartQty).Quantity = arrPart(nPartQty).Quantity + .Quantity(.RealSizeQty)
                            .Quantity(.RealSizeQty) = 0
                            .Index(.RealSizeQty) = 0
                            .RealSizeQty = .RealSizeQty - 1
                        End If

                    End If

                    lngFind = .RealSizeQty
                    
                    If lngFind > 0 Then
                        '可以回溯
                        If arrPart(.Index(lngFind)).Length <= lngMinLength And udtSolution.Quantity(lngFind) >= 2 Then
                            '一次性回溯两根
                            udtSolution.Quantity(lngFind) = udtSolution.Quantity(lngFind) - 2
                            arrPart(.Index(lngFind)).Quantity = arrPart(.Index(lngFind)).Quantity + 2
                            lngOffcut = lngOffcut + (arrPart(.Index(lngFind)).Length + udtPara.CuttingWaste) * 2
                        Else
                            '一次性回溯一根
                            udtSolution.Quantity(lngFind) = udtSolution.Quantity(lngFind) - 1
                            arrPart(.Index(lngFind)).Quantity = arrPart(.Index(lngFind)).Quantity + 1
                            lngOffcut = lngOffcut + arrPart(.Index(lngFind)).Length + udtPara.CuttingWaste
                        End If
                        
                        Debug.Assert udtSolution.Quantity(lngFind) >= 0
                        
                        '转入下一型材段
                        lngCount = .Index(lngFind)
                        
                        '调整尺寸的使用数量
                        If udtSolution.Quantity(lngFind) = 0 Then
                            .Index(lngFind) = 0
                            .RealSizeQty = .RealSizeQty - 1
                        End If

                    Else
                        '无法再回溯, 最后搜索到的方案即为最佳方案, 退出循环
                        Exit For
                    End If

                End With

            Else
                '非最后一个型材段, 转下一型材段

            End If

        End With

    Next

    On Error GoTo 0
    Exit Function

ErrorMsg:
    GenerateBestFirstSolution.Offcut = nRawLength
    On Error GoTo 0
    
End Function

