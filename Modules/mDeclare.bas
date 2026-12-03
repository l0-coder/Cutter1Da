Attribute VB_Name = "mDeclare"
Option Explicit

Public Const K As Long = 1000
Public Const SIZEBASE As Long = 3
Public Const WASTEBASE As Long = 100000
Public Const CUTSIZEALLOWED = 5
Public Const CUTPRIORITY As Long = 3
Public Const LONGMAX As Long = 2147483647
Public Const PRIORITYBASE As Long = LONGMAX / K
Public Const WASTEPRIORITY As Long = PRIORITYBASE * 2
Public Const MDB_PARTA = 65536
Public Const MDB_PARTB = 55296
Public Const CHAR_SPLIT As String = ";"

Public Type PoleLayout
    Length As Long
    OffcutLength As Long
    Quantity As Long
    ConcurrentQty As Long
    Efficiency As Single
    Identifier As String
    LengthLayout As String
    IdentifierLayout As String
End Type

'浮动窗体的函数声明
Public Declare Function SetWindowPos Lib "user32" (ByVal hwnd As Long, ByVal hWndInsertAfter As Long, ByVal X As Long, ByVal y As Long, ByVal cx As Long, ByVal cy As Long, ByVal wFlags As Long) As Long
Public Const SWP_NOMOVE = &H2
Public Const SWP_NOSIZE = &H1
Public Const FLAG = SWP_NOMOVE Or SWP_NOSIZE
Public Const HWND_NOTOPMOST = -2
Public Const HWND_TOPMOST = -1
Public Const HWND_BOTTOM = 1

Public Const MAX_SIZEQTY As Long = 50
Public Const LEN_SOLUTION As Long = 10000
Public Const LEN_PART As Long = 1000
Public Const LEN_STEP As Long = 50
Public Const LEN_PARTROW As Long = 10000
Public Const SCALEK As Long = 10
Public Const LEN_IDENTIFIER As Long = 10000
Public Const LEN_SECTION As Long = 1000

Public Const PARA_CUTTINGWASTE As String = "Cutting Waste"      '锯片消耗
Public Const PARA_HEADPRESERVE As String = "Head Preserve"      '料首保留
Public Const PARA_TAILPRESERVE As String = "Tail Preserve"      '料尾保留
Public Const PARA_OFFCUTPRESERVE As String = "Offcut Preserve"  '入库余料长度
Public Const PARA_OFFCUTWASTE As String = "Offcut Waste"        '废料长度
Public Const PARA_OFFCUTMAXWASTE As String = "Offcut MAX Waste" '余料的废料长度
Public Const PARA_MAXSIZEQTY As String = "Max Size Qty"         '最大切割尺寸数
Public Const PARA_OFFCUTLIMITED As String = "Offcut Limited"    '限制余料尺寸
Public Const PARA_OFFCUTFIRST As String = "Offcut First"        '余料优先
Public Const PARA_TCUTTINGSTYLE As String = "T Cutting Style"   'T 型材对称切割模式
Public Const PARA_PROFILEWIDTH As String = "Profile Width"      '型材宽度
Public Const PARA_PARENTHWND As String = "Parent Hwnd"          '父窗体句柄
Public Const PARA_OPTIMUMSTYLE As String = "Optimum Style"      '优化算法选择
Public Const PARA_LONGFIRST As String = "Long First"            '长料优先
Public Const PARA_PARADELIVERSTYLE As String = "Para Deliver Style"     '优化参数传递形式, 0-属性/1-文件
Public Const PARA_RESULTDELIVERSTYLE As String = "Result Deliver Style" '优化结果返回形式, 0-属性/1-文件
Public Const PARA_DOUBLEPARTCUTTING As String = "Double Part Cutting"   '双料切割
Public Const PARA_IDENTIFIERENABLED As String = "Identifier Enabled"    '是否启用标识
Public Const PARA_CONCURRENTQTY As String = "Concurrent Qty"            '同时切割的根数
Public Const PARA_CONCURRENTDECREASE As String = "Concurrent Decrease"  '允许自动调整同时切割的根数
Public Const PARA_CONCURRENTOFFCUT As String = "Concurrent Offcut"      '当剩余料头长度大于此值时自动减少同时切割的根数
Public Const PARA_FINDRAWLENGTH As String = "Find Raw Length"   '查找合适的原料尺寸并优化, 即定尺优化
Public Const PARA_FINDRAWLIMITED As String = "Find Raw Limited" '当所需原料数量大于此值时定尺优化
Public Const PARA_FINDRAWLOWER As String = "Find Raw Lower"     '定尺时允许的最小长度
Public Const PARA_FINDRAWUPPER As String = "Find Raw Upper"     '定尺时允许的最大长度

Public Const VER_DATA As Single = 1#
Public Const VER_RESULT As Single = 2#

Public Type Part
    Length As Long
    Quantity As Long
    'ModQty As Long
End Type

Public Type Solution
    RawIndex As Long
    RawQuantity As Long
    Offcut As Long
    RealSizeQty As Long
    ConcurrentQty As Long
    RawLength As Long
    Index(1 To MAX_SIZEQTY) As Long
    Quantity(1 To MAX_SIZEQTY) As Long
End Type

Public Type PartIdentifier
    ID As String * 16
    Length As Long
    Quantity As Long
End Type

Public Type OptimumParameter
    HeadPreserve As Long                '料首保留
    TailPreserve As Long                '料尾保留
    CuttingWaste As Long                '锯片消耗
    OffcutPreserve As Long              '限制料头上限
    OffcutWaste As Long                 '限制料头下限
    OffcutMaxWaste As Long              '当余料切割后剩余的料头小于此值时可以使用余料切割
    OffcutLimited As Boolean            '限制料头长度
    MaxSizeQty As Long                  '允许的最大切割尺寸
    OffcutFirst As Boolean              '余料优先
    TCuttingStyle As Boolean            'T 型材省料切割模式
    ProfileWidth As Long                'T 型材的宽度
    FindRawLength As Boolean            '定尺优化
    FindRawLimited As Long              '当原料需求数量大于等于此值时可定尺
    FindRawLower As Long                '定尺原料最小长度
    FindRawUpper As Long                '定尺原料最大长度
    ParentHwnd As Long                  '父窗体句柄
    OptimumStyle As Long                '优化模式
    LongFirst As Boolean                '长料优先
    ParaDeliverStyle As Long            '参数传递形式, 0-属性, 1-文件
    ResultDeliverStyle As Long          '优化结果返回形式, 0-属性, 1-文件
    ConcurrentQty As Long               '同时切割的根数
    ConcurrentDecrease As Boolean       '自动减少同时切割的根数
    ConcurrentOffcut    As Long         '当剩余料头的长度大于此值时自动减少同时切割的数量
    IdentifierEnabled As Boolean        '是否启用标识
    DataSource As Long                  '数据来源, 0- 未定义, 1-EASY SO, 2-门窗专家/铝窗专家/门窗工程师, 3-myAwm
End Type


