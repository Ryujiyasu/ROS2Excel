Attribute VB_Name = "RtpsApp"
Option Explicit
'===========================================================
' RtpsApp: 受信ループと開始・停止
'
'  Application.OnTime は1秒刻みなので使わず、user32 の SetTimer に
'  AddressOf でコールバックを渡して 50ms ごとに受信箱を覗く。
'
'  ソケットは3つ
'    - マルチキャスト 239.255.0.1:7400  (みんなの SPDP)
'    - メタトラフィック ユニキャスト 7410+2p (自分宛ての SEDP・HEARTBEAT・ACKNACK)
'    - ユーザー ユニキャスト 7411+2p     (購読したトピックのデータ: Lv3 で使う)
'
'  ※受信中に VBA を編集しないこと。コールバック先が消えて Excel ごと落ちる。
'    先に「停止」を押す。
'===========================================================

Private Declare PtrSafe Function SetTimer Lib "user32" ( _
    ByVal hWnd As LongPtr, ByVal nIDEvent As LongPtr, _
    ByVal uElapse As Long, ByVal lpTimerFunc As LongPtr) As LongPtr
Private Declare PtrSafe Function KillTimer Lib "user32" ( _
    ByVal hWnd As LongPtr, ByVal nIDEvent As LongPtr) As Long
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Private Declare PtrSafe Function GetTickCount64 Lib "kernel32" () As LongLong

Private Const SPDP_GROUP As String = "239.255.0.1"
Private Const NAME_TIMER As String = "RtpsTimerId"
Private Const NAME_SOCK As String = "RtpsSockets"
Private Const MAX_PER_TICK As Long = 200
Private Const ANNOUNCE_SEC As Double = 3

Private mSock As LongPtr                ' マルチキャスト受信
Private mTimer As LongPtr
Private mBusy As Boolean
Private mBuf() As Byte
Private mPackets As Long
Private mStatusBase As String
Private mNextHousekeep As Double
Private mNextAnnounce As Double
Private mNextPose As Double
Private mPosePeriod As Double            ' 日付シリアル単位

'-----------------------------------------------------------
' ボタンから呼ぶ
'-----------------------------------------------------------
Public Sub StartListen()
    Dim msg As String
    On Error GoTo Fail
    StopListen
    OpenAll
    mTimer = SetTimer(0, 0, CfgInterval(), AddressOf RtpsTimerProc)
    If mTimer = 0 Then Err.Raise vbObjectError + 10, "RtpsApp", "SetTimer 失敗"
    RememberHandles
    Exit Sub
Fail:
    msg = Err.Description
    StopListen
    SetStatus "エラー: " & msg
    MsgBox msg, vbExclamation, "受信を開始できません"
End Sub

Public Sub StopListen()
    Dim t As LongPtr, lst As String, parts() As String, k As Long
    t = mTimer
    If t = 0 Then t = RecallHandle(NAME_TIMER)
    If t <> 0 Then KillTimer 0, t

    If RtpsNode.IsOn() Or mSock <> 0 Then
        On Error Resume Next
        RtpsNode.StopNode True                       ' 退出の SPDP を送ってから閉じる
        On Error GoTo 0
        If mSock <> 0 Then RtpsNet.CloseSocket mSock
    Else
        ' VBA がリセットされて変数が消えたとき: 控えておいたソケットを閉じる
        lst = RecallText(NAME_SOCK)
        If Len(lst) > 0 Then
            parts = Split(lst, ",")
            For k = 0 To UBound(parts)
                If Len(parts(k)) > 0 Then RtpsNet.CloseSocket CLngPtr(parts(k))
            Next
        End If
    End If
    mTimer = 0
    mSock = 0
    ForgetHandles
    If mPackets > 0 Then
        SetStatus "停止中  (受信 " & mPackets & " 件)"
    Else
        SetStatus "停止中"
    End If
End Sub

'-----------------------------------------------------------
' Windows のタイマーから呼ばれる。ここでエラーを外に出すと落ちるので全部握る
'-----------------------------------------------------------
Public Sub RtpsTimerProc(ByVal hWnd As LongPtr, ByVal uMsg As Long, _
                         ByVal idEvent As LongPtr, ByVal dwTime As Long)
    If mSock = 0 Then
        KillTimer 0, idEvent        ' VBA がリセットされて迷子になったタイマーを自分で止める
        Exit Sub
    End If
    If mBusy Then Exit Sub
    mBusy = True
    On Error Resume Next
    If Application.Ready Then        ' セル編集中は触らない (パケットはソケットに溜まる)
        PollAll
        If Err.Number <> 0 Then SetStatus "エラー: " & Err.Description: Err.Clear
    End If
    mBusy = False
End Sub

'-----------------------------------------------------------
' テスト・自動化用: 指定秒数だけ同期的に動かす (戻り値 = 受信パケット数)
'-----------------------------------------------------------
Public Function ListenFor(ByVal seconds As Double) As Long
    Dim t0 As LongLong, total As Long
    StopListen
    OpenAll
    t0 = GetTickCount64()                        ' Timer は 0 時に 0 へ戻るので、日付をまたぐと終わらなくなる
    Do While GetTickCount64() - t0 < seconds * 1000
        total = total + PollAll()
        DoEvents
        Sleep 20
    Loop
    StopListen
    ListenFor = total
End Function

' 自動テスト用: 例外を文字列で返す (COM 越しだと VBA のエラー文が消えるため)
Public Function ListenForReport(ByVal seconds As Double) As String
    On Error GoTo Fail
    ListenForReport = CStr(ListenFor(seconds)) & " (joined: " & RtpsNet.JoinedIfaces() & ") " & NodeStats()
    Exit Function
Fail:
    ListenForReport = "ERR " & Err.Number & ": " & Err.Description & " [" & Err.Source & "]"
    StopListen
End Function

'-----------------------------------------------------------
' 中身
'-----------------------------------------------------------
Private Sub OpenAll()
    Dim port As Long, d As Long
    d = CfgDomain()
    port = 7400 + 250 * d
    ReDim mBuf(0 To 65535)
    mSock = RtpsNet.OpenMulticast(port, SPDP_GROUP, CfgIfaces())
    RtpsNode.StartNode d, CfgIfaces(), _
                       CfgText("B6", "rt/turtle1/cmd_vel"), CfgText("B7", "geometry_msgs::msg::dds_::Twist_"), _
                       CfgText("B9", "rt/turtle1/pose"), CfgText("B10", "turtlesim_msgs::msg::dds_::Pose_"), _
                       CfgText("B8", "excel")
    UpsertEndpoint RtpsNode.OwnSub(), SELF_VENDOR, NowPrecise()
    UpsertEndpoint RtpsNode.OwnPub(), SELF_VENDOR, NowPrecise()
    UpsertEndpoint RtpsNode.OwnDisc(), SELF_VENDOR, NowPrecise()
    mPosePeriod = 1# / CfgPoseHz() / 86400#
    RtpsNode.SetDropRate CfgDropPct()
    mNextPose = 0
    mPackets = 0
    mNextHousekeep = 0
    mNextAnnounce = NowPrecise() + ANNOUNCE_SEC / 86400#
    mStatusBase = "参加中  ドメイン " & d & "  " & RtpsNode.Describe() & _
                  "  [" & RtpsNet.JoinedIfaces() & "]"
    SetStatus mStatusBase
End Sub

' 3つのソケットを読み切り、必要なら定期処理をする。戻り値 = 読んだ件数
Private Function PollAll() As Long
    Dim got As Long, t As Double
    got = Drain(mSock)
    got = got + Drain(RtpsNode.MetaSock())
    got = got + Drain(RtpsNode.UserSock())
    mPackets = mPackets + got

    t = NowPrecise()
    Turtle.TurtleStep t                          ' 亀を進める (指令が1秒途絶えたら止まる)
    If t >= mNextPose Then                       ' 亀の姿勢を rt/turtle1/pose で喋る
        Dim x As Double, y As Double, th As Double, lv As Double, av As Double
        Turtle.GetPose x, y, th, lv, av
        RtpsNode.PublishPose x, y, th, lv, av
        mNextPose = t + mPosePeriod
    End If
    If t >= mNextAnnounce Then                 ' 3秒に1回: SPDP と HEARTBEAT
        RtpsNode.Announce
        mNextAnnounce = t + ANNOUNCE_SEC / 86400#
    End If
    If t >= mNextHousekeep Then                  ' 1秒に1回: リース切れの判定と状態表示
        CheckLeases t
        RtpsNode.WriterHeartbeats
        SetStatus mStatusBase & "  受信 " & mPackets & " 件 (cmd_vel " & RtpsNode.UserDataCount() & _
                  ")  送信 pose " & RtpsNode.PublishedCount() & " 件 (読み手 " & RtpsNode.MatchedReaders() & _
                  ", 再送 " & RtpsNode.ResentCount() & ")  グラフ読み手 " & RtpsNode.GraphReaders()
        mNextHousekeep = t + 1# / 86400#
    End If
    PollAll = got
End Function

Private Function Drain(ByVal s As LongPtr) As Long
    Dim k As Long, n As Long, i As Long, got As Long
    Dim ip As String, port As Long, src As String, t As Double, vendor As String
    Dim msg As RtpsMessage

    If s = 0 Then Exit Function
    For k = 1 To MAX_PER_TICK
        n = RtpsNet.RecvFrom(s, mBuf, ip, port)
        If n = RtpsNet.RECV_NONE Then Exit For
        If n = RtpsNet.RECV_FAIL Then
            Err.Raise vbObjectError + 11, "RtpsApp", "recvfrom 失敗 (" & RtpsNet.LastError() & ")"
        End If
        If n > 0 Then
            Dim c0 As Double, c1 As Double, c2 As Double, c3 As Double
            c0 = Timer
            t = NowPrecise()
            src = ip & ":" & port
            msg = RtpsParse.ParseMessage(mBuf, n)
            c1 = Timer
            vendor = msg.Vendor
            If msg.Prefix = RtpsNode.Prefix() Then vendor = SELF_VENDOR
            AppendLog t, src, n, msg
            For i = 1 To RtpsParse.SpdpCount()
                UpsertParticipant RtpsParse.SpdpAt(i), vendor, src, t
            Next
            c2 = Timer
            RtpsNode.HandleMessage msg, mBuf, t
            c3 = Timer
            If c3 - c0 > 0.1 Then          ' 診断: 遅かった1通の内訳 (ミリ秒) をログの G 列へ
                With ThisWorkbook.Worksheets(SH_LOG)
                    .Cells(.Rows.Count, 1).End(xlUp).Offset(0, 6).Value = _
                        "parse=" & Int((c1 - c0) * 1000) & " sheet=" & Int((c2 - c1) * 1000) & " node=" & Int((c3 - c2) * 1000)
                End With
            End If
            got = got + 1
        End If
    Next
    Drain = got
End Function

Private Function CfgDomain() As Long
    Dim v As Variant
    v = ThisWorkbook.Worksheets(SH_CFG).Range("B2").Value
    If Not IsNumeric(v) Or IsEmpty(v) Then v = 0
    If v < 0 Or v > 232 Then Err.Raise vbObjectError + 12, "RtpsApp", "ドメインIDは 0～232 です"
    CfgDomain = CLng(v)
End Function

Private Function CfgIfaces() As String
    CfgIfaces = CfgText("B3", "auto")
End Function

Private Function CfgText(ByVal addr As String, ByVal dflt As String) As String
    CfgText = Trim$(CStr(ThisWorkbook.Worksheets(SH_CFG).Range(addr).Value))
    If Len(CfgText) = 0 Then CfgText = dflt
End Function

Private Function CfgPoseHz() As Double
    Dim v As Variant
    v = ThisWorkbook.Worksheets(SH_CFG).Range("B11").Value
    If Not IsNumeric(v) Or IsEmpty(v) Then v = 10
    If v < 1 Then v = 1
    If v > 50 Then v = 50
    CfgPoseHz = CDbl(v)
End Function

Private Function CfgDropPct() As Double
    Dim v As Variant
    v = ThisWorkbook.Worksheets(SH_CFG).Range("B12").Value
    If Not IsNumeric(v) Or IsEmpty(v) Then v = 0
    If v < 0 Then v = 0
    If v > 90 Then v = 90
    CfgDropPct = CDbl(v)
End Function

' テスト用: 送受信の数をまとめて返す
Public Function NodeStats() As String
    NodeStats = "cmd_vel=" & RtpsNode.UserDataCount() & " pose_sent=" & RtpsNode.PublishedCount() & _
                " readers=" & RtpsNode.MatchedReaders() & " dropped=" & RtpsNode.DroppedCount() & _
                " resent=" & RtpsNode.ResentCount() & " graph_readers=" & RtpsNode.GraphReaders()
End Function

' テスト用: 設定セルを書き換える (COM から呼ぶ)
Public Sub SetConfig(ByVal addr As String, ByVal v As Variant)
    ThisWorkbook.Worksheets(SH_CFG).Range(addr).Value = v
End Sub

Private Function CfgInterval() As Long
    Dim v As Variant
    v = ThisWorkbook.Worksheets(SH_CFG).Range("B4").Value
    If Not IsNumeric(v) Or IsEmpty(v) Then v = 50
    If v < 10 Then v = 10
    CfgInterval = CLng(v)
End Function

'-----------------------------------------------------------
' タイマーIDとソケットを「名前」に控えておく。
' VBA がリセットされて変数が消えても、停止ボタンで後始末できるように。
'-----------------------------------------------------------
Private Sub RememberHandles()
    On Error Resume Next
    ThisWorkbook.Names.Add Name:=NAME_TIMER, RefersTo:="=" & CStr(mTimer), Visible:=False
    ThisWorkbook.Names.Add Name:=NAME_SOCK, Visible:=False, RefersTo:="=""" & _
        CStr(mSock) & "," & CStr(RtpsNode.MetaSock()) & "," & CStr(RtpsNode.UserSock()) & """"
End Sub

' ブックを開いたときにも呼ぶ (前回保存時の値は別プロセスのものなので捨てる)
Public Sub ForgetHandles()
    On Error Resume Next
    ThisWorkbook.Names(NAME_TIMER).Delete
    ThisWorkbook.Names(NAME_SOCK).Delete
End Sub

Private Function RecallHandle(ByVal nm As String) As LongPtr
    Dim s As String
    On Error GoTo None
    s = ThisWorkbook.Names(nm).RefersTo
    RecallHandle = CLngPtr(Mid$(s, 2))
    Exit Function
None:
    RecallHandle = 0
End Function

Private Function RecallText(ByVal nm As String) As String
    Dim s As String
    On Error GoTo None
    s = ThisWorkbook.Names(nm).RefersTo          ' ="1,2,3"
    RecallText = Replace(Mid$(s, 2), """", "")
    Exit Function
None:
    RecallText = ""
End Function
