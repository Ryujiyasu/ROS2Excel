Attribute VB_Name = "ExcelView"
Option Explicit
'===========================================================
' ExcelView: シートへの表示 (参加者一覧・受信ログ・設定)
'===========================================================

Public Const SH_PART As String = "参加者"
Public Const SH_EP As String = "エンドポイント"
Public Const SH_LOG As String = "ログ"
Public Const SH_CFG As String = "設定"
Public Const SELF_VENDOR As String = "Excel (このブック)"

Private Const HDR_ROW As Long = 4
Private Const TOP_ROW As Long = 5
Private Const CF_LAST_ROW As Long = 2000
Private Const LOG_MAX As Long = 5000

Private Const C_STATE As Long = 1
Private Const C_PREFIX As Long = 2
Private Const C_VENDOR As Long = 3
Private Const C_SRC As Long = 4
Private Const C_FIRST As Long = 5
Private Const C_LAST As Long = 6
Private Const C_COUNT As Long = 7
Private Const C_PROTO As Long = 8
Private Const C_DOMAIN As Long = 9
Private Const C_LEASE As Long = 10
Private Const C_USER As Long = 11
Private Const C_NAME As Long = 12
Private Const C_PROPS As Long = 13
Private Const C_META_UC As Long = 14
Private Const C_META_MC As Long = 15
Private Const C_DEF_UC As Long = 16
Private Const C_DEF_MC As Long = 17
Private Const NCOL As Long = 17

' エンドポイント シート (見出しは 1 行目)
Private Const E_STATE As Long = 1
Private Const E_KIND As Long = 2
Private Const E_ROS As Long = 3
Private Const E_TOPIC As Long = 4
Private Const E_TYPE As Long = 5
Private Const E_REL As Long = 6
Private Const E_DUR As Long = 7
Private Const E_VENDOR As Long = 8
Private Const E_PART As Long = 9
Private Const E_GUID As Long = 10
Private Const E_TIME As Long = 11
Private Const E_HASH As Long = 12        ' Lv6: 型ハッシュ (RIHS01)。自分の型と同じなら緑
Private Const E_NCOL As Long = 12

Public Const ST_ALIVE As String = "生存"
Public Const ST_GONE As String = "退出"
Public Const ST_LOST As String = "途絶"

'-----------------------------------------------------------
' 受信結果の反映
'-----------------------------------------------------------
Public Sub UpsertParticipant(info As SpdpInfo, ByVal vendor As String, _
                             ByVal src As String, ByVal t As Double)
    Dim ws As Worksheet, f As Range, r As Long
    If Len(info.Prefix) = 0 Then Exit Sub
    Set ws = ThisWorkbook.Worksheets(SH_PART)

    Set f = ws.Columns(C_PREFIX).Find(What:=info.Prefix, LookIn:=xlValues, _
                                      LookAt:=xlWhole, MatchCase:=False)
    If f Is Nothing Then
        r = ws.Cells(ws.Rows.Count, C_PREFIX).End(xlUp).Row + 1
        If r < TOP_ROW Then r = TOP_ROW
        ws.Cells(r, C_PREFIX).Value = info.Prefix
        ws.Cells(r, C_FIRST).Value = t
    Else
        r = f.Row
    End If

    If info.Disposed Then
        ws.Cells(r, C_STATE).Value = ST_GONE
        MarkEndpointsOf info.Prefix, ST_GONE
    Else
        ws.Cells(r, C_STATE).Value = ST_ALIVE
    End If
    ws.Cells(r, C_LAST).Value = t
    ws.Cells(r, C_COUNT).Value = ws.Cells(r, C_COUNT).Value + 1
    SetIf ws.Cells(r, C_VENDOR), vendor
    SetIf ws.Cells(r, C_SRC), src
    SetIf ws.Cells(r, C_PROTO), info.Proto
    SetIf ws.Cells(r, C_DOMAIN), info.DomainId
    SetIf ws.Cells(r, C_USER), info.UserData
    SetIf ws.Cells(r, C_NAME), info.EntityName
    SetIf ws.Cells(r, C_PROPS), info.Props
    SetIf ws.Cells(r, C_META_UC), info.MetaUni
    SetIf ws.Cells(r, C_META_MC), info.MetaMulti
    SetIf ws.Cells(r, C_DEF_UC), info.DefUni
    SetIf ws.Cells(r, C_DEF_MC), info.DefMulti
    If info.LeaseSec < 0 Then
        ws.Cells(r, C_LEASE).Value = "∞"
    ElseIf info.LeaseSec > 0 Then
        ws.Cells(r, C_LEASE).Value = Round(info.LeaseSec, 3)
    End If
End Sub

' リース期間を過ぎても告知が来ない参加者を「途絶」にする
Public Sub CheckLeases(ByVal t As Double)
    Dim ws As Worksheet, r As Long, lastRow As Long, v As Variant, seen As Variant
    Set ws = ThisWorkbook.Worksheets(SH_PART)
    lastRow = ws.Cells(ws.Rows.Count, C_PREFIX).End(xlUp).Row
    For r = TOP_ROW To lastRow
        If ws.Cells(r, C_STATE).Value = ST_ALIVE Then
            v = ws.Cells(r, C_LEASE).Value
            seen = ws.Cells(r, C_LAST).Value
            If Not IsEmpty(v) And IsNumeric(v) And IsNumeric(seen) Then
                If v > 0 Then
                    If (t - seen) * 86400# > v Then
                        ws.Cells(r, C_STATE).Value = ST_LOST
                        MarkEndpointsOf ws.Cells(r, C_PREFIX).Value, ST_LOST
                    End If
                End If
            End If
        End If
    Next
End Sub

' SEDP で知ったエンドポイント (DataWriter / DataReader) を1行ずつ
Public Sub UpsertEndpoint(e As SedpInfo, ByVal vendor As String, ByVal t As Double)
    Dim ws As Worksheet, f As Range, r As Long
    If Len(e.EndpointGuid) = 0 Then Exit Sub
    Set ws = ThisWorkbook.Worksheets(SH_EP)
    Set f = ws.Columns(E_GUID).Find(What:=e.EndpointGuid, LookIn:=xlValues, _
                                    LookAt:=xlWhole, MatchCase:=False)
    If f Is Nothing Then
        If e.Disposed Then Exit Sub                  ' 知らない相手の退出は無視
        r = ws.Cells(ws.Rows.Count, E_GUID).End(xlUp).Row + 1
        If r < 2 Then r = 2
        ws.Cells(r, E_GUID).Value = e.EndpointGuid
    Else
        r = f.Row
    End If
    If e.Disposed Then
        ws.Cells(r, E_STATE).Value = ST_GONE
    Else
        ws.Cells(r, E_STATE).Value = ST_ALIVE
        If e.IsPub Then ws.Cells(r, E_KIND).Value = "発行" Else ws.Cells(r, E_KIND).Value = "購読"
        SetIf ws.Cells(r, E_ROS), RosName(e.Topic)
        SetIf ws.Cells(r, E_TOPIC), e.Topic
        SetIf ws.Cells(r, E_TYPE), e.TypeName
        SetIf ws.Cells(r, E_REL), e.Reliability
        SetIf ws.Cells(r, E_DUR), e.Durability
        SetIf ws.Cells(r, E_VENDOR), vendor
        SetIf ws.Cells(r, E_PART), e.ParticipantPrefix
        If Len(e.TypeHash) > 0 And ws.Cells(r, E_HASH).Value <> e.TypeHash Then
            ws.Cells(r, E_HASH).Value = e.TypeHash
            PaintHash ws.Cells(r, E_HASH), e.TypeName, e.TypeHash, (vendor = SELF_VENDOR)
        End If
    End If
    ws.Cells(r, E_TIME).Value = t
End Sub

' 相手の型ハッシュを、Excel が自分で計算した同じ型のハッシュと比べて色を付ける
'   緑 = 一致 (同じ .msg から生まれた型)   赤 = 不一致 (同じ名前で中身が違う型)   色なし = Excel が知らない型
Private Sub PaintHash(c As Range, ByVal ddsType As String, ByVal got As String, ByVal isSelf As Boolean)
    Dim mine As String
    If isSelf Then Exit Sub
    mine = TypeHash.TypeHashOf(ddsType)
    If Len(mine) = 0 Then
        c.Interior.ColorIndex = xlColorIndexNone
    ElseIf mine = got Then
        c.Interior.Color = RGB(198, 239, 206)
        c.Font.Color = RGB(0, 97, 0)
    Else
        c.Interior.Color = RGB(255, 199, 206)
        c.Font.Color = RGB(156, 0, 6)
    End If
End Sub

' 参加者がいなくなったら、その参加者のエンドポイントも同じ状態にする
Public Sub MarkEndpointsOf(ByVal pfx As String, ByVal state As String)
    Dim ws As Worksheet, r As Long, lastRow As Long
    Set ws = ThisWorkbook.Worksheets(SH_EP)
    lastRow = ws.Cells(ws.Rows.Count, E_GUID).End(xlUp).Row
    For r = 2 To lastRow
        If ws.Cells(r, E_PART).Value = pfx And ws.Cells(r, E_STATE).Value = ST_ALIVE Then
            ws.Cells(r, E_STATE).Value = state
        End If
    Next
End Sub

' ミリ秒つきの現在時刻 (Excel の日付シリアル値)
Public Function NowPrecise() As Double
    NowPrecise = CDbl(Date) + Timer / 86400#
End Function

Public Sub AppendLog(ByVal t As Double, ByVal src As String, ByVal n As Long, msg As RtpsMessage)
    Dim ws As Worksheet, r As Long
    Set ws = ThisWorkbook.Worksheets(SH_LOG)
    r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    If r > LOG_MAX Then
        ws.Range(ws.Rows(2), ws.Rows(LOG_MAX)).ClearContents
        r = 2
    End If
    If msg.Valid Then
        ws.Cells(r, 1).Resize(1, 6).Value = Array(t, src, n, msg.Vendor, msg.Prefix, msg.Summary)
    Else
        ws.Cells(r, 1).Resize(1, 6).Value = Array(t, src, n, "(RTPSではない)", "", "")
    End If
End Sub

' テスト用: 状態表示の文字列 (COM からはメソッド経由の方が拒否時に確実に例外になる)
Public Function StatusText() As String
    StatusText = CStr(ThisWorkbook.Worksheets(SH_PART).Range("A2").Value)
End Function

Public Sub SetStatus(ByVal s As String)
    On Error Resume Next
    ThisWorkbook.Worksheets(SH_PART).Range("A2").Value = s
End Sub

Public Sub ClearAll()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(SH_PART)
    ws.Range(ws.Rows(TOP_ROW), ws.Rows(ws.Rows.Count)).ClearContents
    Set ws = ThisWorkbook.Worksheets(SH_EP)
    ws.Range(ws.Rows(2), ws.Rows(ws.Rows.Count)).ClearContents
    With ws.Range(ws.Cells(2, E_HASH), ws.Cells(ws.Rows.Count, E_HASH))
        .Interior.ColorIndex = xlColorIndexNone
        .Font.ColorIndex = xlColorIndexAutomatic
    End With
    Set ws = ThisWorkbook.Worksheets(SH_LOG)
    ws.Range(ws.Rows(2), ws.Rows(ws.Rows.Count)).ClearContents
    Turtle.TurtleReset
End Sub

Private Sub SetIf(c As Range, ByVal s As String)
    If Len(s) > 0 Then c.Value = s
End Sub

'-----------------------------------------------------------
' ブックの組み立て (build.ps1 から1回だけ呼ぶ。手動で再実行しても可)
'-----------------------------------------------------------
Public Sub SetupWorkbook()
    Dim wsG As Worksheet, wsP As Worksheet, wsE As Worksheet, wsL As Worksheet, wsC As Worksheet, i As Long

    Set wsG = EnsureSheet(SH_GRID)
    Set wsP = EnsureSheet(SH_PART)
    Set wsE = EnsureSheet(SH_EP)
    Set wsL = EnsureSheet(SH_LOG)
    Set wsC = EnsureSheet(SH_CFG)

    Application.DisplayAlerts = False
    For i = ThisWorkbook.Worksheets.Count To 1 Step -1
        Select Case ThisWorkbook.Worksheets(i).Name
            Case SH_GRID, SH_PART, SH_EP, SH_LOG, SH_CFG
            Case Else: ThisWorkbook.Worksheets(i).Delete
        End Select
    Next
    Application.DisplayAlerts = True
    wsG.Move Before:=ThisWorkbook.Worksheets(1)
    wsP.Move After:=wsG
    wsE.Move After:=wsP
    wsL.Move After:=wsE
    wsC.Move After:=wsL

    SetupConfig wsC
    SetupLog wsL
    SetupEndpoints wsE
    SetupParticipants wsP
    Turtle.SetupGrid wsG
End Sub

Private Function EnsureSheet(ByVal nm As String) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(nm)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = nm
    End If
    Set EnsureSheet = ws
End Function

Private Sub SetupParticipants(ws As Worksheet)
    Dim heads As Variant, widths As Variant, k As Long, fc As FormatCondition, rng As Range

    ws.Cells.Font.Name = "Meiryo UI"
    ws.Cells.Font.Size = 10
    With ws.Range("A1")
        .Value = "【ROS2/VBA】Excelで始めるROS 2  ― Lv2 参加表明 (SPDP / SEDP)"
        .Font.Size = 14
        .Font.Bold = True
    End With
    ws.Range("A2").Value = "停止中"
    ws.Range("A2").Font.Color = RGB(89, 89, 89)
    ws.Rows(3).RowHeight = 28

    heads = Array("状態", "GUIDプレフィックス", "DDS実装", "送信元", "初観測", "最終観測", "受信数", _
                  "RTPS", "ドメイン", "リース(秒)", "USER_DATA", "名前", "ホスト/プロセス", _
                  "メタ ユニキャスト", "メタ マルチキャスト", "データ ユニキャスト", "データ マルチキャスト")
    widths = Array(7, 36, 22, 19, 13, 13, 7, 6, 8, 9, 16, 16, 40, 24, 22, 24, 22)
    For k = 0 To NCOL - 1
        ws.Cells(HDR_ROW, k + 1).Value = heads(k)
        ws.Columns(k + 1).ColumnWidth = widths(k)
    Next
    With ws.Range(ws.Cells(HDR_ROW, 1), ws.Cells(HDR_ROW, NCOL))
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(34, 58, 94)
    End With

    ' 数値に化けないよう文字列書式に (例: "2.3" や "01.10....")
    ws.Columns(C_PREFIX).NumberFormat = "@"
    ws.Columns(C_SRC).NumberFormat = "@"
    ws.Columns(C_PROTO).NumberFormat = "@"
    For k = C_USER To NCOL
        ws.Columns(k).NumberFormat = "@"
    Next
    ws.Columns(C_FIRST).NumberFormat = "hh:mm:ss.000"
    ws.Columns(C_LAST).NumberFormat = "hh:mm:ss.000"
    ws.Range(ws.Cells(HDR_ROW, 1), ws.Cells(HDR_ROW, NCOL)).NumberFormat = "General"
    ws.Range("A1:A2").NumberFormat = "General"

    ' 状態で色分け (条件付き書式の相対参照は選択セル基準なので A5 を選んでから足す)
    ws.Activate
    ws.Range("A" & TOP_ROW).Select
    Set rng = ws.Range(ws.Cells(TOP_ROW, 1), ws.Cells(CF_LAST_ROW, NCOL))
    rng.FormatConditions.Delete
    Set fc = rng.FormatConditions.Add(Type:=xlExpression, Formula1:="=$A" & TOP_ROW & "=""" & ST_GONE & """")
    fc.Font.Color = RGB(140, 140, 140)
    fc.Interior.Color = RGB(237, 237, 237)
    Set fc = rng.FormatConditions.Add(Type:=xlExpression, Formula1:="=$A" & TOP_ROW & "=""" & ST_LOST & """")
    fc.Font.Color = RGB(156, 87, 0)
    fc.Interior.Color = RGB(255, 235, 156)
    Set fc = ws.Range(ws.Cells(TOP_ROW, 1), ws.Cells(CF_LAST_ROW, 1)).FormatConditions.Add( _
        Type:=xlExpression, Formula1:="=$A" & TOP_ROW & "=""" & ST_ALIVE & """")
    fc.Font.Color = RGB(0, 97, 0)
    fc.Interior.Color = RGB(198, 239, 206)

    On Error Resume Next
    ws.Buttons.Delete
    On Error GoTo 0
    AddButton ws, 0, "受信開始", "StartListen"
    AddButton ws, 1, "停止", "StopListen"
    AddButton ws, 2, "クリア", "ClearAll"

    On Error Resume Next
    ActiveWindow.FreezePanes = False
    ws.Range("A" & TOP_ROW).Select
    ActiveWindow.FreezePanes = True
    ActiveWindow.DisplayGridlines = True
    On Error GoTo 0
End Sub

Private Sub AddButton(ws As Worksheet, ByVal idx As Long, ByVal caption As String, ByVal macro As String)
    Dim b As Object, x As Double, y As Double
    x = ws.Range("A3").Left + 4 + idx * 96
    y = ws.Range("A3").Top + 3
    Set b = ws.Buttons.Add(x, y, 88, 22)
    b.Caption = caption
    b.OnAction = macro
    b.Name = "btn_" & macro
End Sub

Private Sub SetupEndpoints(ws As Worksheet)
    Dim heads As Variant, widths As Variant, k As Long, fc As FormatCondition, rng As Range
    ws.Cells.Font.Name = "Meiryo UI"
    ws.Cells.Font.Size = 10
    heads = Array("状態", "種別", "ROS 2 名", "トピック", "型", "信頼性", "耐久性", _
                  "DDS実装", "参加者", "エンドポイントGUID", "最終更新", "型ハッシュ (RIHS01)")
    widths = Array(7, 6, 24, 28, 40, 13, 16, 22, 36, 48, 13, 80)
    For k = 0 To E_NCOL - 1
        ws.Cells(1, k + 1).Value = heads(k)
        ws.Columns(k + 1).ColumnWidth = widths(k)
    Next
    For k = E_ROS To E_GUID
        ws.Columns(k).NumberFormat = "@"
    Next
    ws.Columns(E_TIME).NumberFormat = "hh:mm:ss.000"
    With ws.Range(ws.Cells(1, 1), ws.Cells(1, E_NCOL))
        .NumberFormat = "General"
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(34, 58, 94)
    End With

    ws.Activate
    ws.Range("A2").Select
    Set rng = ws.Range(ws.Cells(2, 1), ws.Cells(CF_LAST_ROW, E_NCOL))
    rng.FormatConditions.Delete
    Set fc = rng.FormatConditions.Add(Type:=xlExpression, Formula1:="=$A2=""" & ST_GONE & """")
    fc.Font.Color = RGB(140, 140, 140)
    fc.Interior.Color = RGB(237, 237, 237)
    Set fc = rng.FormatConditions.Add(Type:=xlExpression, Formula1:="=$A2=""" & ST_LOST & """")
    fc.Font.Color = RGB(156, 87, 0)
    fc.Interior.Color = RGB(255, 235, 156)
    Set fc = rng.FormatConditions.Add(Type:=xlExpression, Formula1:="=$H2=""" & SELF_VENDOR & """")
    fc.Interior.Color = RGB(221, 235, 247)
    Set fc = ws.Range(ws.Cells(2, 1), ws.Cells(CF_LAST_ROW, 1)).FormatConditions.Add( _
        Type:=xlExpression, Formula1:="=$A2=""" & ST_ALIVE & """")
    fc.Font.Color = RGB(0, 97, 0)
    fc.Interior.Color = RGB(198, 239, 206)

    ' 型ハッシュの色は UpsertEndpoint が直接付ける (条件付き書式で COUNTIFS を使うと、書き込みのたびに再計算で固まる)
    ws.Columns(E_HASH).NumberFormat = "@"
    ws.Cells(1, E_HASH).NumberFormat = "General"

    On Error Resume Next
    ActiveWindow.FreezePanes = False
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = True
    On Error GoTo 0
End Sub

Private Sub SetupLog(ws As Worksheet)
    Dim heads As Variant, widths As Variant, k As Long
    ws.Cells.Font.Name = "Meiryo UI"
    ws.Cells.Font.Size = 10
    heads = Array("時刻", "送信元", "バイト", "DDS実装", "GUIDプレフィックス", "サブメッセージ", "処理が遅かったとき (ms)")
    widths = Array(13, 19, 7, 22, 36, 80, 30)
    For k = 0 To 6
        ws.Cells(1, k + 1).Value = heads(k)
        ws.Columns(k + 1).ColumnWidth = widths(k)
    Next
    ws.Columns(1).NumberFormat = "hh:mm:ss.000"
    ws.Columns(2).NumberFormat = "@"
    ws.Columns(5).NumberFormat = "@"
    ws.Columns(6).NumberFormat = "@"
    With ws.Range("A1:G1")
        .NumberFormat = "General"
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(34, 58, 94)
    End With
    On Error Resume Next
    ws.Activate
    ActiveWindow.FreezePanes = False
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = True
    On Error GoTo 0
End Sub

Private Sub SetupConfig(ws As Worksheet)
    ws.Cells.Font.Name = "Meiryo UI"
    ws.Cells.Font.Size = 10
    ws.Range("A1").Value = "設定"
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 14

    ws.Range("A2").Value = "ドメインID"
    ws.Range("B2").Value = 0
    ws.Range("C2").Value = "ROS_DOMAIN_ID と同じ値 (0～232)"

    ws.Range("A3").Value = "受信インターフェース"
    ws.Range("B3").NumberFormat = "@"
    ws.Range("B3").Value = "auto"
    ws.Range("C3").Value = "auto = マルチキャスト可能な全インターフェース。IPをカンマ区切りでも可 (0.0.0.0 は OS 任せ)"

    ws.Range("A4").Value = "ポーリング間隔(ms)"
    ws.Range("B4").Value = 50
    ws.Range("C4").Value = "SetTimer の間隔"

    ws.Range("A5").Value = "受信先"
    ws.Range("B5").Formula = "=""239.255.0.1:""&(7400+250*B2)"
    ws.Range("C5").Value = "SPDP のマルチキャスト (PB=7400, DG=250, d0=0)"

    ws.Range("A6").Value = "購読するトピック"
    ws.Range("B6").NumberFormat = "@"
    ws.Range("B6").Value = "rt/turtle1/cmd_vel"
    ws.Range("C6").Value = "DDS 上の名前 (ROS 2 の /turtle1/cmd_vel)"

    ws.Range("A7").Value = "型"
    ws.Range("B7").NumberFormat = "@"
    ws.Range("B7").Value = "geometry_msgs::msg::dds_::Twist_"
    ws.Range("C7").Value = "DDS 上の型名 (ROS 2 の geometry_msgs/msg/Twist)"

    ws.Range("A8").Value = "参加者名"
    ws.Range("B8").NumberFormat = "@"
    ws.Range("B8").Value = "excel"
    ws.Range("C8").Value = "SPDP の ENTITY_NAME"

    ws.Range("A9").Value = "発行するトピック"
    ws.Range("B9").NumberFormat = "@"
    ws.Range("B9").Value = "rt/turtle1/pose"
    ws.Range("C9").Value = "DDS 上の名前 (ROS 2 の /turtle1/pose)"

    ws.Range("A10").Value = "型"
    ws.Range("B10").NumberFormat = "@"
    ws.Range("B10").Value = "turtlesim_msgs::msg::dds_::Pose_"
    ws.Range("C10").Value = "DDS 上の型名 (Jazzy 以降の turtlesim_msgs/msg/Pose。Humble なら turtlesim::msg::dds_::Pose_)"

    ws.Range("A11").Value = "発行の頻度(Hz)"
    ws.Range("B11").Value = 10
    ws.Range("C11").Value = "1～50。読み手がいないときは送らない"

    ws.Range("A12").Value = "わざと落とす(%)"
    ws.Range("B12").Value = 0
    ws.Range("C12").Value = "試験用。pose の新規送信をこの割合で送らない (読み手の ACKNACK で再送されるのを確かめる)"

    ws.Columns(1).ColumnWidth = 22
    ws.Columns(2).ColumnWidth = 34
    ws.Columns(3).ColumnWidth = 60
    ws.Range("B2:B4,B6:B12").Interior.Color = RGB(255, 255, 204)
End Sub
