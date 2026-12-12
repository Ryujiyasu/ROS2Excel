Attribute VB_Name = "Turtle"
Option Explicit
'===========================================================
' Turtle: Excel 方眼紙の turtlesim (Lv3)
'
'  - 動き方は本家 turtlesim と同じ
'      画面は 11.088889 四方、亀は (5.544445, 5.544445) 向き 0 から出発
'      cmd_vel を受けたらその速度で進み、1 秒新しい指令が来なければ止まる
'      壁に当たったら止まる (はみ出さない)
'  - 描画は図形を使わず、セルだけ
'      亀のいるセル   = 亀の絵文字 (U+1F422)
'      通ったセル     = 数値 1
'      色は全部条件付き書式 (文字なら亀色、1 なら軌跡色)
'===========================================================

Public Const SH_GRID As String = "方眼紙"
Public Const GRID_N As Long = 44                 ' 44 x 44 マス
Private Const GRID_TOP As Long = 3               ' 方眼の左上 = B3
Private Const GRID_LEFT As Long = 2
Private Const FIELD As Double = 11.088889        ' turtlesim の画面の大きさ
Private Const HOME As Double = 5.544445
Private Const CMD_TIMEOUT As Double = 1#         ' 秒
Private Const SUBSTEP As Double = 0.016           ' 本家の更新周期 (62.5Hz) に合わせて刻む
Private Const PI As Double = 3.14159265358979

Private mInit As Boolean
Private mX As Double, mY As Double, mTh As Double
Private mVx As Double, mVy As Double, mWz As Double
Private mLastCmd As Double                       ' 最後に cmd_vel を受けた時刻 (日付シリアル)
Private mLastStep As Double
Private mRow As Long, mCol As Long
Private mCount As Long
Private mHitWall As Boolean

'-----------------------------------------------------------
' 公開
'-----------------------------------------------------------
Public Sub TurtleReset()
    Dim ws As Worksheet
    Set ws = GridSheet()
    If ws Is Nothing Then Exit Sub
    GridRange(ws).ClearContents
    mX = HOME: mY = HOME: mTh = 0
    mVx = 0: mVy = 0: mWz = 0
    mLastCmd = 0
    mLastStep = 0
    mCount = 0
    mHitWall = False
    mRow = 0: mCol = 0
    mInit = True
    Draw ws, True
End Sub

' cmd_vel が届いた
Public Sub OnTwist(ByVal lx As Double, ByVal ly As Double, ByVal lz As Double, _
                   ByVal ax As Double, ByVal ay As Double, ByVal az As Double, ByVal t As Double)
    Dim ws As Worksheet
    If Not mInit Then TurtleReset
    TurtleStep t                                 ' 直前までの動きを片付けてから速度を変える
    mVx = lx: mVy = ly: mWz = az
    mLastCmd = t
    mCount = mCount + 1
    Set ws = GridSheet()
    If ws Is Nothing Then Exit Sub
    With ws.Cells(GRID_TOP + 6, GRID_LEFT + GRID_N + 2)
        .Offset(0, 1).Value = lx
        .Offset(1, 1).Value = az
        .Offset(2, 1).Value = mCount
        .Offset(3, 1).Value = t
    End With
End Sub

' 時間を進める (受信ループから毎回呼ぶ)
Public Sub TurtleStep(ByVal t As Double)
    Dim dt As Double, n As Long, k As Long, h As Double, nx As Double, ny As Double
    Dim ws As Worksheet
    If Not mInit Then Exit Sub
    If mLastStep = 0 Then mLastStep = t: Exit Sub
    dt = (t - mLastStep) * 86400#
    mLastStep = t
    If dt <= 0 Then Exit Sub
    If dt > 1 Then dt = 1                        ' Excel が止まっていた分は飛ばす

    If mLastCmd = 0 Or (t - mLastCmd) * 86400# > CMD_TIMEOUT Then
        mVx = 0: mVy = 0: mWz = 0
    End If
    If mVx = 0 And mVy = 0 And mWz = 0 Then Exit Sub

    n = Int(dt / SUBSTEP) + 1
    h = dt / n
    For k = 1 To n
        mTh = mTh + mWz * h
        nx = mX + (Cos(mTh) * mVx - Sin(mTh) * mVy) * h
        ny = mY + (Sin(mTh) * mVx + Cos(mTh) * mVy) * h
        mHitWall = (nx < 0 Or nx > FIELD Or ny < 0 Or ny > FIELD)
        mX = Clamp(nx, 0, FIELD)
        mY = Clamp(ny, 0, FIELD)
    Next
    mTh = NormAngle(mTh)

    Set ws = GridSheet()
    If Not ws Is Nothing Then Draw ws, False
End Sub

' 今の姿勢 (turtlesim/msg/Pose と同じ並び)。指令が途絶えていれば速度は 0
Public Sub GetPose(ByRef x As Double, ByRef y As Double, ByRef th As Double, _
                   ByRef lv As Double, ByRef av As Double)
    If Not mInit Then TurtleReset
    x = mX: y = mY: th = mTh
    lv = mVx: av = mWz
End Sub

' テスト用: 今の姿勢と、軌跡として塗られたマスの数
Public Function PoseText() As String
    Dim ws As Worksheet, trail As Long
    Set ws = GridSheet()
    If Not ws Is Nothing Then trail = Application.WorksheetFunction.CountIf(GridRange(ws), 1)
    PoseText = "x=" & Format$(mX, "0.000") & " y=" & Format$(mY, "0.000") & _
               " theta=" & Format$(mTh, "0.000") & " cmd=" & mCount & " trail=" & trail
End Function

'-----------------------------------------------------------
' 描画
'-----------------------------------------------------------
Private Sub Draw(ws As Worksheet, ByVal force As Boolean)
    Dim r As Long, c As Long
    c = GRID_LEFT + Clamp(Int(mX / FIELD * GRID_N), 0, GRID_N - 1)
    r = GRID_TOP + GRID_N - 1 - Clamp(Int(mY / FIELD * GRID_N), 0, GRID_N - 1)   ' y は上向き

    If r <> mRow Or c <> mCol Or force Then
        If mRow > 0 Then TrailLine ws, mRow, mCol, r, c
        ws.Cells(r, c).Value = TurtleChar()
        mRow = r: mCol = c
    End If

    With ws.Cells(GRID_TOP, GRID_LEFT + GRID_N + 2)
        .Offset(0, 1).Value = Round(mX, 4)
        .Offset(1, 1).Value = Round(mY, 4)
        .Offset(2, 1).Value = Round(mTh, 4)
        If mHitWall Then .Offset(3, 1).Value = "壁にぶつかった" Else .Offset(3, 1).Value = ""
    End With
End Sub

' 前のマスから今のマスまで、間を飛ばさないように軌跡を引く (ブレゼンハム)
Private Sub TrailLine(ws As Worksheet, ByVal r0 As Long, ByVal c0 As Long, ByVal r1 As Long, ByVal c1 As Long)
    Dim dr As Long, dc As Long, sr As Long, sc As Long, e As Long, e2 As Long
    dr = Abs(r1 - r0): dc = Abs(c1 - c0)
    sr = Sgn(r1 - r0): sc = Sgn(c1 - c0)
    e = dc - dr
    Do
        If r0 = r1 And c0 = c1 Then Exit Do
        ws.Cells(r0, c0).Value = 1
        e2 = 2 * e
        If e2 > -dr Then e = e - dr: c0 = c0 + sc
        If e2 < dc Then e = e + dc: r0 = r0 + sr
    Loop
End Sub

' 亀の絵文字 U+1F422 (VBA の文字列は UTF-16 なのでサロゲートペアで書く)。向きは右の表示欄の θ で見る
Private Function TurtleChar() As String
    TurtleChar = ChrW$(&HD83D) & ChrW$(&HDC22)
End Function

'-----------------------------------------------------------
' 方眼紙シートの組み立て (SetupWorkbook から呼ぶ)
'-----------------------------------------------------------
Public Sub SetupGrid(ws As Worksheet)
    Dim rng As Range, fc As FormatCondition, w As Double, k As Long, info As Range
    ws.Cells.Font.Name = "Meiryo UI"
    ws.Cells.Font.Size = 9
    With ws.Range("A1")
        .Value = "Turtlebot On Excel"
        .Font.Size = 14
        .Font.Bold = True
    End With

    ' 正方形のマス: 列幅を決めて、その幅 (ポイント) に行の高さを合わせる
    ws.Range(ws.Columns(GRID_LEFT), ws.Columns(GRID_LEFT + GRID_N - 1)).ColumnWidth = 2.2
    w = ws.Columns(GRID_LEFT).Width
    ws.Range(ws.Rows(GRID_TOP), ws.Rows(GRID_TOP + GRID_N - 1)).RowHeight = w
    ws.Columns(1).ColumnWidth = 2.2

    Set rng = GridRange(ws)
    rng.NumberFormat = ";;;@"                    ' 数値 (軌跡の 1) は見せない、文字 (亀) は見せる
    rng.HorizontalAlignment = xlCenter
    rng.VerticalAlignment = xlCenter
    rng.Font.Name = "Segoe UI Emoji"
    rng.Font.Bold = False
    rng.Font.Size = 12
    rng.Interior.Color = RGB(69, 86, 255)        ' 本家 turtlesim の背景色
    rng.Borders.LineStyle = xlContinuous
    rng.Borders.Color = RGB(90, 106, 255)
    rng.BorderAround xlContinuous, xlMedium, , RGB(20, 30, 120)

    ws.Activate
    rng.Cells(1, 1).Select
    rng.FormatConditions.Delete
    Set fc = rng.FormatConditions.Add(Type:=xlExpression, Formula1:="=ISTEXT(" & rng.Cells(1, 1).Address(False, False) & ")")
    fc.Interior.Color = RGB(179, 184, 255)       ' 亀 (絵文字が見えるように、軌跡と同じ明るい色の上に置く)
    fc.Font.Color = RGB(0, 110, 40)              ' セルの絵文字は単色で描かれ、文字色が付く
    Set fc = rng.FormatConditions.Add(Type:=xlExpression, Formula1:="=" & rng.Cells(1, 1).Address(False, False) & "=1")
    fc.Interior.Color = RGB(179, 184, 255)       ' 軌跡

    ' 右側の表示欄
    ws.Columns(GRID_LEFT + GRID_N).ColumnWidth = 2.2
    ws.Columns(GRID_LEFT + GRID_N + 1).ColumnWidth = 2.2
    ws.Columns(GRID_LEFT + GRID_N + 2).ColumnWidth = 14
    ws.Columns(GRID_LEFT + GRID_N + 3).ColumnWidth = 16
    Set info = ws.Cells(GRID_TOP, GRID_LEFT + GRID_N + 2)
    info.Offset(0, 0).Value = "x"
    info.Offset(1, 0).Value = "y"
    info.Offset(2, 0).Value = "θ (rad)"
    info.Offset(3, 0).Value = ""
    info.Offset(5, 0).Value = "受信した cmd_vel"
    info.Offset(5, 0).Font.Bold = True
    info.Offset(6, 0).Value = "linear.x"
    info.Offset(7, 0).Value = "angular.z"
    info.Offset(8, 0).Value = "受信数"
    info.Offset(9, 0).Value = "最終受信"
    info.Offset(9, 1).NumberFormat = "hh:mm:ss.000"
    info.Offset(0, 0).Resize(10, 1).Font.Color = RGB(89, 89, 89)
    info.Offset(0, 1).Resize(10, 1).HorizontalAlignment = xlRight
    info.Offset(11, 0).Value = "ros2 run turtlesim turtle_teleop_key で動きます"
    info.Offset(12, 0).Value = "1 秒指令が来ないと止まります (本家と同じ)"
    info.Offset(11, 0).Resize(2, 1).Font.Color = RGB(128, 128, 128)

    On Error Resume Next
    ws.Buttons.Delete
    On Error GoTo 0
    AddGridButton ws, 0, "受信開始", "StartListen"
    AddGridButton ws, 1, "停止", "StopListen"
    AddGridButton ws, 2, "亀リセット", "TurtleReset"

    ActiveWindow.DisplayGridlines = False
    ActiveWindow.Zoom = 100
    mInit = False
    TurtleReset
End Sub

Private Sub AddGridButton(ws As Worksheet, ByVal idx As Long, ByVal caption As String, ByVal macro As String)
    Dim b As Object, x As Double, y As Double
    x = ws.Cells(GRID_TOP + 15 + idx * 2, GRID_LEFT + GRID_N + 2).Left
    y = ws.Cells(GRID_TOP + 15 + idx * 2, GRID_LEFT + GRID_N + 2).Top
    Set b = ws.Buttons.Add(x, y, 100, 22)
    b.Caption = caption
    b.OnAction = macro
    b.Name = "btn_" & macro
End Sub

'-----------------------------------------------------------
' 小物
'-----------------------------------------------------------
Private Function GridSheet() As Worksheet
    On Error Resume Next
    Set GridSheet = ThisWorkbook.Worksheets(SH_GRID)
End Function

Private Function GridRange(ws As Worksheet) As Range
    Set GridRange = ws.Range(ws.Cells(GRID_TOP, GRID_LEFT), _
                             ws.Cells(GRID_TOP + GRID_N - 1, GRID_LEFT + GRID_N - 1))
End Function

Private Function Clamp(ByVal v As Double, ByVal lo As Double, ByVal hi As Double) As Double
    If v < lo Then v = lo
    If v > hi Then v = hi
    Clamp = v
End Function

Private Function NormAngle(ByVal a As Double) As Double
    Do While a > PI: a = a - 2 * PI: Loop
    Do While a <= -PI: a = a + 2 * PI: Loop
    NormAngle = a
End Function
