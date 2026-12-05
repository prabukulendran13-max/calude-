Attribute VB_Name = "CellKart"
'
' Cell Kart for Excel
' An original kart racer drawn in spreadsheet cells. Every pixel of the track
' is a cell holding a palette number, and conditional formatting paints it.
'
' Double-click START on the Race sheet (or run CK_Start) to race.
' Windows: Left/Right steer, Up gas, Down brake, Space item, Ctrl+Z undo, Esc stop.
' Mac: gas is automatic; Left/Right steer, Down brake, or double-click ITEM / UNDO.
'
' Cheats are spreadsheet moves: type 999 in SPEED, use View > Freeze Panes,
' change a seeker's Target cell, or type a racer's name in an empty Target cell.
'
' Track, sprite and palette data live on the hidden Data sheet. build_xlsm.py
' generates them and fills in the constants block below.
'
Option Explicit

'@@CONSTS@@

' ---------- engine constants ----------
Private Const SEGL As Double = 200
Private Const ROADW As Double = 1000
Private Const CAMH As Double = 1100
Private Const CAMD As Double = 0.83909963117728
Private Const PZ As Double = 923.009594295008
Private Const DRAWN As Long = 120
Private Const BASESPD As Double = 9500
Private Const SEEKSPD As Double = 7500
Private Const HISTN As Long = 90

' ---------- loaded data ----------
Private gLoaded As Boolean
Private NSEG As Long, TL As Double, NBOX As Long
Private sCurve() As Double, sY1() As Double, sY2() As Double, sNight() As Double
Private sVD() As Boolean, sFin() As Boolean
Private sSpr1() As Long, sOff1() As Double, sK1() As Double
Private sSpr2() As Long, sOff2() As Double, sK2() As Double
Private bPos() As Double, bX() As Double, bOn() As Boolean, bT() As Double
Private starX(0 To 69) As Double, starY(0 To 69) As Long, starB(0 To 69) As Double
Private hillA(0 To 255) As Double, hillB(0 To 255) As Double
Private spW() As Long, spH() As Long, spO() As Long, spPx() As Long
Private NPAL As Long, palR() As Long, palG() As Long, palB() As Long, lut() As Integer
Private pow2(0 To 15) As Long, glyph(0 To 127) As Long

' ---------- frame ----------
Private buf() As Long, curIdx() As Integer
Private nI() As Long, nZ() As Double, nClip() As Long
Private p1s() As Double, p1x() As Double, p1y() As Double, p1w() As Double
Private p2s() As Double, p2x() As Double, p2y() As Double, p2w() As Double
Private entN(0 To 31) As Long, entK(0 To 31) As Long, entI(0 To 31) As Long
Private entZ(0 To 31) As Double, entX(0 To 31) As Double, nEnt As Long
Private gHor As Long

' ---------- racers (0 is you) ----------
Private rNm(0 To 5) As String
Private rDist(0 To 5) As Double, rX(0 To 5) As Double, rSpd(0 To 5) As Double
Private rLane(0 To 5) As Double, rSkill(0 To 5) As Double
Private rItem(0 To 5) As Long, rItemT(0 To 5) As Double, rSpin(0 To 5) As Double
Private rHitL(0 To 5) As Double, rBoost(0 To 5) As Double
Private rFin(0 To 5) As Boolean, rFt(0 To 5) As Double, rPrev(0 To 5) As Double, rSteer(0 To 5) As Long
Private pFall As Double, pFall0 As Double
Private gRank(0 To 5) As Long, gPlace(0 To 5) As Long

' ---------- seekers: the three rows of the Seekers table ----------
Private skOn(0 To 2) As Boolean, skId(0 To 2) As Long, skFrom(0 To 2) As String, skTgt(0 To 2) As Long
Private skDist(0 To 2) As Double, skX(0 To 2) As Double, skHit(0 To 2) As Double
Private skRes(0 To 2) As String, skEta(0 To 2) As Double, skShown(0 To 2) As String
Private gSid As Long

' ---------- race state ----------
Private gState As Long   ' 0 title, 1 countdown, 2 racing, 3 finished
Private raceT As Double, cdT As Double, doneT As Double, gTime As Double, bgOff As Double, histT As Double
Private gFrozen As Boolean, gLaps As Long, speedVal As Long
Private gCheat(0 To 4) As Long   ' SPEED edits, Freeze Panes, redirects, undos, inserted rows
Private msgBig As String, msgBigT As Double, msgSmall As String, msgSmallT As Double
Private gMsg As String, gMsgT As Double
Private hT(0 To 89) As Double, hD(0 To 89) As Double, hX(0 To 89) As Double
Private hS(0 To 89) As Double, hB(0 To 89) As Double, hN As Long

' ---------- loop and input ----------
Private wsRace As Object
Private gRunning As Boolean, gStopReq As Boolean, gRestart As Boolean
Private gIsMac As Boolean, gKeysOff As Boolean, gAuto As Boolean, gAutoGas As Boolean
Private kLeft As Boolean, kRight As Boolean, kUp As Boolean, kDown As Boolean
Private gItemReq As Boolean, gUndoReq As Boolean, gSpPrev As Boolean, gZPrev As Boolean
Private gMacL As Double, gMacR As Double, gMacD As Double
Private gBadSpeed As Boolean, gLapsSeen As Long
Private shadow(0 To 255) As String
Private autoFall As Boolean, autoFell As Long
Private gNoQpc As Boolean, gTestFrames As Long

' =====================================================================
'  Public entry points
' =====================================================================

' Runs when the workbook opens: draws the title frame and fills the panel.
Public Sub CK_Open()
    On Error Resume Next
    LoadData
    Set wsRace = ThisWorkbook.Worksheets(RACE_SHEET)
    ReadSpeedCell
    NewRace False
    ForceFullFrame
    Render
    WriteFrame
    ClearShadow
    Msg "Double-click START (or the track) to race."
    WritePanel
    FitWindow
End Sub

' Starts a race. Double-click START, or run this macro.
Public Sub CK_Start()
    Dim tLast As Double, tNow As Double, dt As Double, steps As Long, k As Long
    Dim pollT As Double, panelT As Double, fullT As Double
    If gRunning Then
        gRestart = True
        Exit Sub
    End If
    On Error GoTo Fail
    LoadData
    Set wsRace = ThisWorkbook.Worksheets(RACE_SHEET)
    wsRace.Activate
    gRunning = True: gStopReq = False: gRestart = False: gAuto = False
    gIsMac = False
#If Mac Then
    gIsMac = True
#End If
    gAutoGas = gIsMac
    KeysHook True
    CancelKey 2
    UnfreezeWindow
    ReadSpeedCell
    NewRace True
    ClearShadow
    ForceFullFrame
    fullT = 2
    Msg "Go! Left/Right steer, Up gas, Down brake, Space item, Ctrl+Z undo, Esc stops."
    tLast = NowSec()
    Do
        DoEvents
        If gStopReq Then Exit Do
        If gRestart Then
            gRestart = False
            UnfreezeWindow
            ReadSpeedCell
            NewRace True
            ClearShadow
            ForceFullFrame
        End If
        tNow = NowSec()
        dt = tNow - tLast
        If dt < 0 Then dt = dt + 86400
        If dt < 0.02 Then
            Nap 3
        Else
            tLast = tNow
            If dt > 0.2 Then dt = 1 / 30
            If IsLive() Then
                ReadKeys
                pollT = pollT - dt
                If pollT <= 0 Then
                    ReadCells
                    pollT = 0.12
                End If
                If gUndoReq Then
                    gUndoReq = False
                    DoUndo
                End If
                If gItemReq Then
                    gItemReq = False
                    FireItem
                End If
                steps = Int(dt / 0.034) + 1
                For k = 1 To steps
                    UpdateGame dt / steps
                Next
                fullT = fullT - dt
                If fullT <= 0 Then
                    ForceFullFrame
                    fullT = 2
                End If
                Render
                WriteFrame
                If gTestFrames > 0 Then
                    gTestFrames = gTestFrames - 1
                    If gTestFrames = 0 Then gStopReq = True
                End If
                panelT = panelT - dt
                If panelT <= 0 Then
                    WritePanel
                    panelT = 0.15
                End If
                If gState = 3 And doneT > 2.6 Then
                    WritePanel
                    ShowResults
                    Exit Do
                End If
            Else
                Nap 30
            End If
        End If
    Loop
    GoTo Done
Fail:
    If Err.Number = 18 Then
        Msg "Race stopped. Double-click START to race again."
    Else
        Msg "Stopped: " & Err.Description
    End If
    Resume Done
Done:
    On Error Resume Next
    KeysHook False
    CancelKey 1
    gRunning = False
    gTestFrames = 0
    WritePanel
End Sub

' Stops a running race (used when the workbook closes).
Public Sub CK_Stop()
    On Error Resume Next
    gStopReq = True
    KeysHook False
    Application.StatusBar = False
End Sub

' Double-click handler for the Race sheet. Returns True when the click was ours.
Public Function CK_DoubleClick(ByVal Target As Object) As Boolean
    Dim r As Long, c As Long
    On Error Resume Next
    r = Target.Row: c = Target.Column
    If r >= PR_BTN And r <= PR_BTN + 1 And c >= PC0 And c <= PC0 + 3 Then
        CK_DoubleClick = True
        If c <= PC0 + 1 Then
            QueueStart
        ElseIf Not gRunning Then
            Msg "Start the race first: double-click START."
            WritePanel
        ElseIf c = PC0 + 2 Then
            gItemReq = True
        Else
            gUndoReq = True
        End If
        Exit Function
    End If
    If r >= ROW0 And r < ROW0 + GH And c >= COL0 And c < COL0 + GW Then
        CK_DoubleClick = True
        If Not gRunning Then QueueStart
    End If
End Function

' Double-click handler for the Results sheet.
Public Function CK_ResultsDoubleClick(ByVal Target As Object) As Boolean
    On Error Resume Next
    If Target.Row <> RES_BTN Then Exit Function
    If Target.Column > 4 Then Exit Function
    CK_ResultsDoubleClick = True
    If Target.Column >= 3 Then
        ThisWorkbook.Worksheets(RACE_SHEET).Cells(PR_SPEED, PC0 + 1).Value = 100
    End If
    ThisWorkbook.Worksheets(RACE_SHEET).Activate
    QueueStart
End Function

' Keyboard handlers used on a Mac (Application.OnKey).
Public Sub CK_KeyLeft()
    gMacL = Timer
End Sub

Public Sub CK_KeyRight()
    gMacR = Timer
End Sub

Public Sub CK_KeyDown()
    gMacD = Timer
End Sub

Public Sub CK_KeyUp()
    gMacD = 0
End Sub

Public Sub CK_KeyItem()
    gItemReq = True
End Sub

Public Sub CK_KeyUndo()
    gUndoReq = True
End Sub

' =====================================================================
'  Setup
' =====================================================================

Private Sub QueueStart()
    If gRunning Then
        gRestart = True
    Else
        Application.OnTime Now, "'" & ThisWorkbook.Name & "'!CK_Start"
    End If
End Sub

Private Sub LoadData()
    Dim ds As Object, v As Variant, i As Long, j As Long, n As Long, nspr As Long, maxp As Long, o As Long
    Dim a As Double, f As String, parts() As String, g As Long
    If gLoaded Then Exit Sub
    Set ds = ThisWorkbook.Worksheets(DATA_SHEET)
    ' palette
    NPAL = CLng(ds.Cells(1, 1).Value)
    ReDim palR(1 To NPAL): ReDim palG(1 To NPAL): ReDim palB(1 To NPAL)
    v = ds.Range(ds.Cells(2, 1), ds.Cells(2, NPAL)).Value
    For i = 1 To NPAL
        n = CLng(v(1, i))
        palR(i) = n And 255
        palG(i) = (n \ 256) And 255
        palB(i) = (n \ 65536) And 255
    Next
    ReDim lut(0 To 32767)
    ' header
    NSEG = CLng(ds.Cells(3, 1).Value)
    NBOX = CLng(ds.Cells(3, 2).Value)
    nspr = CLng(ds.Cells(3, 3).Value)
    maxp = CLng(ds.Cells(3, 4).Value)
    TL = NSEG * SEGL
    ' item cells: row 5 position, row 6 lane
    ReDim bPos(0 To NBOX - 1): ReDim bX(0 To NBOX - 1): ReDim bOn(0 To NBOX - 1): ReDim bT(0 To NBOX - 1)
    v = ds.Range(ds.Cells(5, 1), ds.Cells(6, NBOX)).Value
    For i = 0 To NBOX - 1
        bPos(i) = v(1, i + 1)
        bX(i) = v(2, i + 1)
        bOn(i) = True
    Next
    ' stars: rows 7 to 9
    v = ds.Range(ds.Cells(7, 1), ds.Cells(9, 70)).Value
    For i = 0 To 69
        starX(i) = v(1, i + 1)
        starY(i) = v(2, i + 1)
        starB(i) = v(3, i + 1)
    Next
    ' track: one row per segment from row 11
    ReDim sCurve(0 To NSEG - 1): ReDim sY1(0 To NSEG - 1): ReDim sY2(0 To NSEG - 1): ReDim sNight(0 To NSEG - 1)
    ReDim sVD(0 To NSEG - 1): ReDim sFin(0 To NSEG - 1)
    ReDim sSpr1(0 To NSEG - 1): ReDim sOff1(0 To NSEG - 1): ReDim sK1(0 To NSEG - 1)
    ReDim sSpr2(0 To NSEG - 1): ReDim sOff2(0 To NSEG - 1): ReDim sK2(0 To NSEG - 1)
    v = ds.Range(ds.Cells(11, 1), ds.Cells(10 + NSEG, 12)).Value
    For i = 0 To NSEG - 1
        sCurve(i) = v(i + 1, 1): sY1(i) = v(i + 1, 2): sY2(i) = v(i + 1, 3)
        sVD(i) = (v(i + 1, 4) <> 0): sNight(i) = v(i + 1, 5): sFin(i) = (v(i + 1, 6) <> 0)
        sSpr1(i) = v(i + 1, 7): sOff1(i) = v(i + 1, 8): sK1(i) = v(i + 1, 9)
        sSpr2(i) = v(i + 1, 10): sOff2(i) = v(i + 1, 11): sK2(i) = v(i + 1, 12)
    Next
    ' sprites: one row each from row 11, column 14: width, height, pixels (-1 is clear)
    ReDim spW(0 To nspr - 1): ReDim spH(0 To nspr - 1): ReDim spO(0 To nspr - 1)
    v = ds.Range(ds.Cells(11, 14), ds.Cells(10 + nspr, 15 + maxp)).Value
    n = 0
    For i = 0 To nspr - 1
        n = n + v(i + 1, 1) * v(i + 1, 2)
    Next
    ReDim spPx(0 To n - 1)
    o = 0
    For i = 0 To nspr - 1
        spW(i) = v(i + 1, 1): spH(i) = v(i + 1, 2): spO(i) = o
        For j = 0 To spW(i) * spH(i) - 1
            spPx(o + j) = v(i + 1, 3 + j)
        Next
        o = o + spW(i) * spH(i)
    Next
    ' hills
    For i = 0 To 255
        a = i / 256 * 6.28318530717959
        hillA(i) = (5 + 2.5 * Sin(a * 3) + 1.8 * Sin(a * 7 + 1) + 1.2 * Sin(a * 13)) * HILLK
        hillB(i) = (3 + 2 * Sin(a * 5 + 2) + 1.5 * Sin(a * 11) + 0.8 * Sin(a * 23)) * HILLK
    Next
    ' 3x5 pixel font
    For i = 0 To 15
        pow2(i) = 2 ^ i
    Next
    f = FONTA & FONTB
    parts = Split(f, " ")
    For i = 0 To UBound(parts)
        If Len(parts(i)) = 17 Then
            g = 0
            For j = 1 To 15
                If Mid$(parts(i), 2 + j, 1) = "1" Then g = g + pow2(j - 1)
            Next
            glyph(AscW(Left$(parts(i), 1))) = g
        End If
    Next
    ' buffers
    ReDim buf(0 To NPIX - 1): ReDim curIdx(0 To NPIX - 1)
    ReDim nI(0 To DRAWN - 1): ReDim nZ(0 To DRAWN - 1): ReDim nClip(0 To DRAWN - 1)
    ReDim p1s(0 To DRAWN - 1): ReDim p1x(0 To DRAWN - 1): ReDim p1y(0 To DRAWN - 1): ReDim p1w(0 To DRAWN - 1)
    ReDim p2s(0 To DRAWN - 1): ReDim p2x(0 To DRAWN - 1): ReDim p2y(0 To DRAWN - 1): ReDim p2w(0 To DRAWN - 1)
    rNm(0) = "You": rNm(1) = "Pivot": rNm(2) = "Macro": rNm(3) = "Vlook": rNm(4) = "Sumi": rNm(5) = "Hex"
    Randomize
    gLoaded = True
End Sub

' =====================================================================
'  Small helpers
' =====================================================================

Private Function Mix(ByVal a As Long, ByVal b As Long, ByVal t As Double) As Long
    Dim ar As Long, ag As Long, ab As Long, br As Long, bg As Long, bb As Long
    If t <= 0 Then
        Mix = a
        Exit Function
    End If
    If t >= 1 Then
        Mix = b
        Exit Function
    End If
    ar = a And 255: ag = (a \ 256) And 255: ab = (a \ 65536) And 255
    br = b And 255: bg = (b \ 256) And 255: bb = (b \ 65536) And 255
    Mix = Int(ar + (br - ar) * t) + Int(ag + (bg - ag) * t) * 256& + Int(ab + (bb - ab) * t) * 65536
End Function

Private Function Clamp(ByVal v As Double, ByVal lo As Double, ByVal hi As Double) As Double
    If v < lo Then
        Clamp = lo
    ElseIf v > hi Then
        Clamp = hi
    Else
        Clamp = v
    End If
End Function

Private Function MinD(ByVal a As Double, ByVal b As Double) As Double
    If a < b Then MinD = a Else MinD = b
End Function

Private Function MaxD(ByVal a As Double, ByVal b As Double) As Double
    If a > b Then MaxD = a Else MaxD = b
End Function

Private Function PMod(ByVal a As Double, ByVal n As Double) As Double
    PMod = a - n * Int(a / n)
End Function

Private Function SegIdx(ByVal z As Double) As Long
    Dim i As Long
    i = Int(PMod(z, TL) / SEGL)
    If i >= NSEG Then i = NSEG - 1
    If i < 0 Then i = 0
    SegIdx = i
End Function

Private Function RoundH(ByVal v As Double) As Long
    RoundH = Int(v + 0.5)
End Function

Private Function OrdS(ByVal n As Long) As String
    Dim s As String
    If (n Mod 10) = 1 And (n Mod 100) <> 11 Then
        s = "st"
    ElseIf (n Mod 10) = 2 And (n Mod 100) <> 12 Then
        s = "nd"
    ElseIf (n Mod 10) = 3 And (n Mod 100) <> 13 Then
        s = "rd"
    Else
        s = "th"
    End If
    OrdS = n & s
End Function

Private Function FmtT(ByVal t As Double) As String
    Dim tt As Long, m As Long, ds As Long
    If t < 0 Then t = 0
    tt = Int(t * 10)
    m = tt \ 600
    ds = tt - m * 600
    FmtT = m & ":" & Format(ds \ 10, "00") & "." & (ds Mod 10)
End Function

Private Function LapOf(ByVal r As Long) As Long
    LapOf = Clamp(Int(rDist(r) / TL) + 1, 1, gLaps)
End Function

Private Sub Msg(ByVal s As String)
    gMsg = s
    gMsgT = 4.5
    If gAuto Then Exit Sub
    On Error Resume Next
    Application.StatusBar = "Cell Kart: " & s
End Sub

Private Sub BigMsg(ByVal s As String, ByVal t As Double)
    msgBig = s
    msgBigT = t
End Sub

Private Sub SmallMsg(ByVal s As String, ByVal t As Double)
    msgSmall = s
    msgSmallT = t
End Sub

Private Function NowSec() As Double
    If gIsMac Or gNoQpc Then
        NowSec = Timer
        Exit Function
    End If
    On Error GoTo NoQpc
    NowSec = CKWin.QpcSec()
    Exit Function
NoQpc:
    gNoQpc = True
    NowSec = Timer
End Function

Private Sub Nap(ByVal ms As Long)
    If gIsMac Or gNoQpc Then Exit Sub
    On Error Resume Next
    CKWin.Nap ms
End Sub

Private Sub CancelKey(ByVal mode As Long)
    On Error Resume Next
    Application.EnableCancelKey = mode
End Sub

Private Function IsLive() As Boolean
    If gTestFrames > 0 Then
        IsLive = True
        Exit Function
    End If
    On Error GoTo Bail
    If Not (ActiveWorkbook Is ThisWorkbook) Then Exit Function
    If ActiveSheet.Name <> RACE_SHEET Then Exit Function
    If Not (gIsMac Or gKeysOff) Then
        If Not CKWin.Foreground() Then Exit Function
    End If
    IsLive = True
    Exit Function
Bail:
    IsLive = True
End Function

Private Sub KeysHook(ByVal hookOn As Boolean)
    Dim ks As Variant, hs As Variant, i As Long
    On Error Resume Next
    ks = Array("{LEFT}", "{RIGHT}", "{UP}", "{DOWN}", " ", "^z", "*z")
    hs = Array("CK_KeyLeft", "CK_KeyRight", "CK_KeyUp", "CK_KeyDown", "CK_KeyItem", "CK_KeyUndo", "CK_KeyUndo")
    For i = 0 To 6
        If Not hookOn Then
            Application.OnKey ks(i)
        ElseIf gIsMac Then
            Application.OnKey ks(i), "'" & ThisWorkbook.Name & "'!" & hs(i)
        ElseIf i < 6 Then
            Application.OnKey ks(i), ""
        End If
    Next
End Sub

Private Sub UnfreezeWindow()
    On Error Resume Next
    If ActiveWindow.FreezePanes Then ActiveWindow.FreezePanes = False
    gFrozen = False
End Sub

Private Sub FitWindow()
    On Error Resume Next
    Dim z As Long
    If Not (ActiveWorkbook Is ThisWorkbook) Then Exit Sub
    If ActiveSheet.Name <> RACE_SHEET Then Exit Sub
    wsRace.Range(wsRace.Cells(1, 1), wsRace.Cells(ROW0 + GH, PC0 + 3)).Select
    ActiveWindow.Zoom = True
    z = ActiveWindow.Zoom
    If z > 100 Then ActiveWindow.Zoom = 100
    ActiveWindow.ScrollRow = 1
    ActiveWindow.ScrollColumn = 1
    wsRace.Cells(PR_BTN, PC0).Select
End Sub

' =====================================================================
'  Race logic
' =====================================================================

Private Sub NewRace(ByVal go As Boolean)
    Dim sk(0 To 4) As Double, i As Long, j As Long, t As Double, slots As Variant, k As Long, r As Long
    sk(0) = 0.965: sk(1) = 0.95: sk(2) = 0.935: sk(3) = 0.92: sk(4) = 0.9
    For i = 4 To 1 Step -1
        j = Int(Rnd * (i + 1))
        t = sk(i): sk(i) = sk(j): sk(j) = t
    Next
    For i = 0 To 5
        rDist(i) = 0: rX(i) = 0: rSpd(i) = 0: rLane(i) = (Rnd - 0.5) * 0.4
        If i = 0 Then rSkill(i) = 1 Else rSkill(i) = sk(i - 1)
        rItem(i) = 0: rItemT(i) = 0: rSpin(i) = 0: rHitL(i) = 0: rBoost(i) = 0
        rFin(i) = False: rFt(i) = 0: rSteer(i) = 0
    Next
    slots = Array(1, 2, 3, 4, 5, 0)
    For k = 0 To 5
        r = slots(k)
        rDist(r) = -((k \ 2) + 1) * 380 - 60
        If (k And 1) = 1 Then rX(r) = 0.42 Else rX(r) = -0.42
        rPrev(r) = rDist(r)
    Next
    pFall = 0: pFall0 = 0
    For k = 0 To 2
        skOn(k) = False: skRes(k) = "": skHit(k) = 0
        WriteTarget k
    Next
    hN = 0: raceT = 0: doneT = 0: histT = 0: bgOff = 0
    gLaps = ReadLaps()
    gCheat(0) = 0: gCheat(1) = 0: gCheat(2) = 0: gCheat(3) = 0: gCheat(4) = 0
    If speedVal > 100 Then gCheat(0) = 1
    For i = 0 To NBOX - 1
        bOn(i) = True: bT(i) = 0
    Next
    msgBig = "": msgBigT = 0: msgSmall = "": msgSmallT = 0
    gItemReq = False: gUndoReq = False
    Standings
    If go Then
        gState = 1
        cdT = 3.2
    Else
        gState = 0
    End If
End Sub

Private Sub Standings()
    Dim i As Long, j As Long, a As Long, b As Long, t As Long
    For i = 0 To 5
        gRank(i) = i
    Next
    For i = 1 To 5
        j = i
        Do While j > 0
            a = gRank(j - 1): b = gRank(j)
            If Ahead(b, a) Then
                t = gRank(j - 1): gRank(j - 1) = gRank(j): gRank(j) = t
                j = j - 1
            Else
                Exit Do
            End If
        Loop
    Next
    For i = 0 To 5
        gPlace(gRank(i)) = i
    Next
End Sub

' True when racer a is ahead of racer b in the standings.
Private Function Ahead(ByVal a As Long, ByVal b As Long) As Boolean
    If rFin(a) And rFin(b) Then
        Ahead = rFt(a) < rFt(b)
    ElseIf rFin(a) Then
        Ahead = True
    ElseIf rFin(b) Then
        Ahead = False
    Else
        Ahead = rDist(a) > rDist(b)
    End If
End Function

Private Function Crossed(ByVal r As Long, ByVal pos As Double) As Boolean
    Dim a As Double, d As Double, e As Double
    a = PMod(rPrev(r), TL)
    d = rDist(r) - rPrev(r)
    e = a + d
    If d <= 0 Then Exit Function
    Crossed = (pos > a And pos <= e) Or (pos + TL > a And pos + TL <= e)
End Function

Private Sub Pickup(ByVal r As Long)
    Dim b As Long
    For b = 0 To NBOX - 1
        If bOn(b) Then
            If Abs(rX(r) - bX(b)) <= 0.24 Then
                If Crossed(r, bPos(b)) Then
                    bOn(b) = False
                    bT(b) = 2.2
                    If rItem(r) = 0 Then
                        If Rnd < 0.65 Then rItem(r) = 1 Else rItem(r) = 2
                        rItemT(r) = 1 + Rnd * 3.5
                        If r = 0 Then
                            If rItem(r) = 1 Then
                                Msg "Got a Seeker. Press Space to fire it at the racer ahead."
                            Else
                                Msg "Got a Fill Down boost. Press Space."
                            End If
                        End If
                    End If
                End If
            End If
        End If
    Next
End Sub

Private Function AheadOf(ByVal r As Long) As Long
    Dim i As Long
    i = gPlace(r)
    If i > 0 Then AheadOf = gRank(i - 1) Else AheadOf = gRank(1)
End Function

Private Sub UseItem(ByVal r As Long)
    Dim t As Long, i As Long
    If rItem(r) = 0 Then Exit Sub
    If rItem(r) = 2 Then
        rBoost(r) = 1.4
        rItem(r) = 0
        If r = 0 Then SmallMsg "BOOST", 1.4
        Exit Sub
    End If
    If r = 0 Then
        t = AheadOf(0)
    Else
        i = gPlace(r)
        If i = 0 Then
            t = gRank(1)
        ElseIf Rnd < 0.5 Then
            t = gRank(0)
        Else
            t = gRank(i - 1)
        End If
    End If
    If rFin(t) Then
        t = -1
        For i = 0 To 5
            If Not rFin(gRank(i)) And gRank(i) <> r Then
                t = gRank(i)
                Exit For
            End If
        Next
        If t < 0 Then
            rItem(r) = 0
            Exit Sub
        End If
    End If
    If FireSeeker(r, t, "", -1) Then rItem(r) = 0 Else rItemT(r) = 1.5
End Sub

' Puts a seeker in a row of the Seekers table. src is the racer firing it, or -1.
Private Function FireSeeker(ByVal src As Long, ByVal t As Long, ByVal label As String, ByVal slot As Long) As Boolean
    Dim k As Long, fromR As Long
    If slot < 0 Then
        For k = 0 To 2
            If Not skOn(k) Then
                slot = k
                Exit For
            End If
        Next
    End If
    If slot < 0 Then
        If src <= 0 Then Msg "The Seekers table only has 3 rows. Wait for one to land."
        Exit Function
    End If
    gSid = gSid + 1
    skOn(slot) = True: skId(slot) = gSid: skTgt(slot) = t: skHit(slot) = 0: skRes(slot) = "": skEta(slot) = 0
    If label <> "" Then skFrom(slot) = label Else skFrom(slot) = rNm(src)
    If src >= 0 Then fromR = src Else fromR = 0
    If src >= 0 Then skDist(slot) = rDist(fromR) + 180 Else skDist(slot) = rDist(fromR) + 420
    skX(slot) = rX(fromR)
    WriteTarget slot
    If t = 0 And src > 0 Then Msg skFrom(slot) & " fired a seeker at you. Change its Target cell!"
    FireSeeker = True
End Function

Private Function HitRacer(ByVal t As Long) As Boolean
    If rFin(t) Then Exit Function
    If t = 0 And pFall > 0 Then Exit Function
    rSpin(t) = 1.4
    rHitL(t) = 1.8
    rSpd(t) = rSpd(t) * 0.25
    If t = 0 Then BigMsg "#REF!", 1.2
    HitRacer = True
End Function

Private Sub StartFall()
    pFall = 0.0001
    pFall0 = raceT
    rSpd(0) = rSpd(0) * 0.5
    Msg "You fell off the Causeway. Press Ctrl+Z to undo."
End Sub

Private Sub DoUndo()
    Dim ref As Double, k As Long, i As Long
    If gState <> 2 Or rFin(0) Or hN = 0 Then
        Msg "Nothing to undo."
        Exit Sub
    End If
    If pFall > 0 Then ref = pFall0 - 2 Else ref = raceT - 2
    k = 0
    For i = hN - 1 To 0 Step -1
        If hT(i) <= ref Then
            k = i
            Exit For
        End If
    Next
    rDist(0) = hD(k): rX(0) = hX(k): rSpd(0) = hS(k): rBoost(0) = hB(k)
    rSpin(0) = 0: pFall = 0: rPrev(0) = rDist(0)
    hN = k
    gCheat(3) = gCheat(3) + 1
    SmallMsg "UNDO", 1.4
    Msg "Undo: Drive. Rewound you 2 seconds."
End Sub

Private Sub FireItem()
    If gState <> 2 Then
        Msg "Items work once the race is on."
        Exit Sub
    End If
    If pFall > 0 Or rFin(0) Then Exit Sub
    If rItem(0) = 0 Then
        Msg "No item. Drive through a + cell, or type a racer's name in an empty seeker Target cell."
        Exit Sub
    End If
    UseItem 0
End Sub

Private Sub UpdatePlayer(ByVal dt As Double)
    Dim i As Long, mult As Double, maxS As Double, sp As Double, steer As Double, gas As Boolean, r As Long, d As Double
    i = SegIdx(rDist(0))
    If pFall > 0 Then
        pFall = pFall + dt
        If pFall > 2.6 Then
            pFall = 0: rX(0) = 0: rSpd(0) = 0
            Msg "Respawned. Ctrl+Z would have been quicker."
        End If
        Exit Sub
    End If
    mult = Sqr(MaxD(speedVal, 0) / 100)
    maxS = BASESPD * mult
    If rBoost(0) > 0 Then maxS = maxS * 1.35
    sp = rSpd(0) / BASESPD
    If rFin(0) Then
        rX(0) = rX(0) + Clamp(-rX(0), -dt, dt)
        rSpd(0) = rSpd(0) + Clamp(BASESPD * 0.6 - rSpd(0), -BASESPD * dt, BASESPD * 0.3 * dt)
    ElseIf rSpin(0) > 0 Then
        rSpin(0) = rSpin(0) - dt
        rSpd(0) = MaxD(0, rSpd(0) - BASESPD * 1.4 * dt)
    Else
        steer = dt * 2.1 * MinD(sp, 2.4)
        If kLeft And Not kRight Then
            rSteer(0) = -1
        ElseIf kRight And Not kLeft Then
            rSteer(0) = 1
        Else
            rSteer(0) = 0
        End If
        rX(0) = rX(0) + rSteer(0) * steer
        gas = kUp Or (gAutoGas And Not kDown)
        If gas Then
            If rSpd(0) < maxS Then rSpd(0) = MinD(maxS, rSpd(0) + BASESPD * 0.42 * MaxD(1, mult) * dt)
        ElseIf kDown Then
            rSpd(0) = rSpd(0) - BASESPD * 1.5 * dt
        Else
            rSpd(0) = rSpd(0) - BASESPD * 0.22 * dt
        End If
    End If
    rX(0) = rX(0) - dt * 2 * sp * sCurve(i) * 0.19
    If Not sVD(i) And Abs(rX(0)) > 1 And rSpd(0) > BASESPD * 0.38 Then rSpd(0) = rSpd(0) - BASESPD * 1.15 * dt
    If rSpd(0) > maxS Then rSpd(0) = MaxD(maxS, rSpd(0) - BASESPD * 1.4 * dt)
    rSpd(0) = MaxD(0, rSpd(0))
    rX(0) = Clamp(rX(0), -2.4, 2.4)
    rBoost(0) = MaxD(0, rBoost(0) - dt)
    If sVD(i) And Abs(rX(0)) > 1.12 And Not rFin(0) Then
        StartFall
        Exit Sub
    End If
    rPrev(0) = rDist(0)
    rDist(0) = rDist(0) + rSpd(0) * dt
    For r = 1 To 5
        d = PMod(rDist(r) - rDist(0) + TL / 2, TL) - TL / 2
        If d > 0 And d < 260 And Abs(rX(r) - rX(0)) < 0.42 And rSpd(0) > rSpd(r) Then
            rSpd(0) = rSpd(r) * 0.9
            If rX(0) >= rX(r) Then rX(0) = rX(0) + 0.07 Else rX(0) = rX(0) - 0.07
        End If
    Next
End Sub

Private Sub UpdateAI(ByVal r As Long, ByVal dt As Double)
    Dim ah As Long, gap As Double, rub As Double, tgt As Double, tx As Double, o As Long, d As Double
    If gFrozen And Not rFin(r) Then
        rSpd(r) = 0
        rPrev(r) = rDist(r)
        Exit Sub
    End If
    If rSpin(r) > 0 Then
        rSpin(r) = rSpin(r) - dt
        rSpd(r) = MaxD(0, rSpd(r) - BASESPD * 1.4 * dt)
        rPrev(r) = rDist(r)
        rDist(r) = rDist(r) + rSpd(r) * dt
        Exit Sub
    End If
    ah = SegIdx(rDist(r) + SEGL * 14)
    gap = rDist(r) - rDist(0)
    If rFin(0) Then rub = 1 Else rub = Clamp(1 - gap / 45000, 0.9, 1.03)
    tgt = BASESPD * rSkill(r) * rub * (1 - Abs(sCurve(ah)) * 0.012)
    If rBoost(r) > 0 Then tgt = tgt * 1.3
    If rFin(r) Then tgt = tgt * 0.6
    rSpd(r) = rSpd(r) + Clamp(tgt - rSpd(r), -BASESPD * 1.2 * dt, BASESPD * 0.38 * dt)
    tx = Clamp(-sCurve(ah) * 0.09, -0.55, 0.55) + rLane(r)
    For o = 0 To 5
        If o <> r Then
            d = PMod(rDist(o) - rDist(r) + TL / 2, TL) - TL / 2
            If d > 0 And d < 900 And Abs(rX(o) - rX(r)) < 0.4 Then
                If rX(o) > rX(r) Then tx = rX(o) - 0.55 Else tx = rX(o) + 0.55
                If d < 300 And rSpd(o) < rSpd(r) Then rSpd(r) = MaxD(rSpd(o), rSpd(r) - BASESPD * 0.6 * dt)
            End If
        End If
    Next
    tx = Clamp(tx, -0.8, 0.8)
    If Abs(tx - rX(r)) > 0.05 Then rSteer(r) = Sgn(tx - rX(r)) Else rSteer(r) = 0
    rX(r) = rX(r) + Clamp(tx - rX(r), -1.1 * dt, 1.1 * dt)
    rPrev(r) = rDist(r)
    rDist(r) = rDist(r) + rSpd(r) * dt
    rBoost(r) = MaxD(0, rBoost(r) - dt)
    If rItem(r) > 0 And Not rFin(r) Then
        rItemT(r) = rItemT(r) - dt
        If rItemT(r) <= 0 Then UseItem r
    End If
End Sub

Private Sub UpdateGame(ByVal dt As Double)
    Dim lapBefore As Long, lapNow As Long, r As Long, b As Long, k As Long, t As Long, gap As Double
    gTime = gTime + dt
    If msgBigT > 0 Then msgBigT = msgBigT - dt
    If msgSmallT > 0 Then msgSmallT = msgSmallT - dt
    If gMsgT > 0 Then
        gMsgT = gMsgT - dt
        If gMsgT <= 0 Then gMsg = ""
    End If
    If gState = 1 Then
        cdT = cdT - dt
        If cdT <= 0 Then
            gState = 2
            BigMsg "GO!", 0.9
        End If
    End If
    If gState <> 2 And gState <> 3 Then Exit Sub
    raceT = raceT + dt
    lapBefore = Int(rDist(0) / TL)
    UpdatePlayer dt
    For r = 1 To 5
        UpdateAI r, dt
    Next
    For r = 0 To 5
        If Not (r = 0 And pFall > 0) And Not (gFrozen And r > 0) Then Pickup r
        rHitL(r) = MaxD(0, rHitL(r) - dt)
        If Not rFin(r) And rDist(r) >= gLaps * TL Then
            rFin(r) = True
            rFt(r) = raceT
            rItem(r) = 0
            If r = 0 Then
                gState = 3
                doneT = 0
                BigMsg "FINISH", 3
                Msg "Finished! Results in a moment."
            End If
        End If
    Next
    lapNow = Int(rDist(0) / TL)
    If lapNow > lapBefore And Not rFin(0) And lapNow > 0 Then
        If lapNow = gLaps - 1 Then
            BigMsg "FINAL LAP", 2
        Else
            BigMsg "LAP " & CStr(lapNow + 1), 1.4
        End If
    End If
    For b = 0 To NBOX - 1
        If Not bOn(b) Then
            bT(b) = bT(b) - dt
            If bT(b) <= 0 Then bOn(b) = True
        End If
    Next
    For k = 0 To 2
        If skOn(k) Then
            If skHit(k) > 0 Then
                skHit(k) = skHit(k) - dt
                If skHit(k) <= 0 Then
                    skOn(k) = False
                    WriteTarget k
                End If
            Else
                t = skTgt(k)
                If rFin(t) Then
                    skHit(k) = 1.2
                    skRes(k) = "Fizzled"
                Else
                    gap = rDist(t) - skDist(k)
                    skEta(k) = Abs(gap) / SEEKSPD
                    If Abs(gap) <= SEEKSPD * dt + 140 Then
                        skHit(k) = 1.4
                        If HitRacer(t) Then
                            skRes(k) = "Hit!"
                            If t = 0 Then Msg skFrom(k) & " hit you with a seeker. Should have changed its Target."
                        Else
                            skRes(k) = "Missed"
                        End If
                    Else
                        skDist(k) = skDist(k) + (rSpd(t) + Sgn(gap) * SEEKSPD) * dt
                    End If
                    skX(k) = skX(k) + (rX(t) - skX(k)) * MinD(1, dt * 3)
                End If
            End If
        End If
    Next
    histT = histT - dt
    If histT <= 0 And gState = 2 And pFall <= 0 And Not rFin(0) Then
        histT = 0.1
        If hN >= HISTN Then
            For k = 1 To HISTN - 1
                hT(k - 1) = hT(k): hD(k - 1) = hD(k): hX(k - 1) = hX(k): hS(k - 1) = hS(k): hB(k - 1) = hB(k)
            Next
            hN = HISTN - 1
        End If
        hT(hN) = raceT: hD(hN) = rDist(0): hX(hN) = rX(0): hS(hN) = rSpd(0): hB(hN) = rBoost(0)
        hN = hN + 1
    End If
    If gState = 3 Then doneT = doneT + dt
    bgOff = bgOff + sCurve(SegIdx(rDist(0))) * (rSpd(0) / BASESPD) * dt * 5
    Standings
End Sub

' =====================================================================
'  Renderer: draws one frame into buf as RGB
' =====================================================================

Private Sub FillRect(ByVal x As Long, ByVal y As Long, ByVal w As Long, ByVal h As Long, ByVal c As Long)
    Dim x0 As Long, x1 As Long, y0 As Long, y1 As Long, yy As Long, xx As Long, o As Long
    x0 = x: If x0 < 0 Then x0 = 0
    x1 = x + w: If x1 > GW Then x1 = GW
    y0 = y: If y0 < 0 Then y0 = 0
    y1 = y + h: If y1 > GH Then y1 = GH
    For yy = y0 To y1 - 1
        o = yy * GW
        For xx = x0 To x1 - 1
            buf(o + xx) = c
        Next
    Next
End Sub

Private Sub SpanRow(ByVal y As Long, ByVal a As Double, ByVal b As Double, ByVal c As Long)
    Dim x0 As Long, x1 As Long, o As Long, x As Long
    x0 = -Int(-(a - 0.5)): If x0 < 0 Then x0 = 0
    x1 = -Int(-(b - 0.5)): If x1 > GW Then x1 = GW
    o = y * GW
    For x = x0 To x1 - 1
        buf(o + x) = c
    Next
End Sub

Private Function TW(ByVal s As String, ByVal sc As Long) As Long
    TW = Len(s) * 4 * sc - sc
End Function

Private Sub Txt(ByVal s As String, ByVal x As Double, ByVal y As Double, ByVal c As Long, ByVal sc As Long, ByVal sh As Long)
    Dim xi As Long, yi As Long, i As Long, k As Long, g As Long, ch As Long
    xi = RoundH(x): yi = RoundH(y)
    If sh >= 0 Then Txt s, xi + sc, yi + sc, sh, sc, -1
    For i = 1 To Len(s)
        ch = AscW(Mid$(s, i, 1))
        g = 0
        If ch >= 0 And ch < 128 Then g = glyph(ch)
        If g <> 0 Then
            For k = 0 To 14
                If (g And pow2(k)) <> 0 Then FillRect xi + (k Mod 3) * sc, yi + (k \ 3) * sc, sc, sc, c
            Next
        End If
        xi = xi + 4 * sc
    Next
End Sub

Private Sub Blit(ByVal id As Long, ByVal x As Double, ByVal y As Double, ByVal w As Double, ByVal h As Double, _
                 ByVal clip As Long, ByVal tint As Long, ByVal tk As Double)
    Dim sw As Long, sh As Long, so As Long, x0 As Long, x1 As Long, y0 As Long, y1 As Long
    Dim kx As Double, ky As Double, py As Long, px As Long, rowO As Long, sx As Long, sy As Long, c As Long, o As Long
    If w < 0.6 Or h < 0.6 Then Exit Sub
    sw = spW(id): sh = spH(id): so = spO(id)
    x0 = -Int(-(x - 0.5)): If x0 < 0 Then x0 = 0
    x1 = -Int(-(x + w - 0.5)): If x1 > GW Then x1 = GW
    y0 = -Int(-(y - 0.5)): If y0 < 0 Then y0 = 0
    y1 = -Int(-(y + h - 0.5))
    If y1 > clip Then y1 = clip
    If y1 > GH Then y1 = GH
    kx = sw / w: ky = sh / h
    For py = y0 To y1 - 1
        sy = Int((py + 0.5 - y) * ky)
        If sy > sh - 1 Then sy = sh - 1
        rowO = so + sy * sw
        o = py * GW
        For px = x0 To x1 - 1
            sx = Int((px + 0.5 - x) * kx)
            If sx > sw - 1 Then sx = sw - 1
            c = spPx(rowO + sx)
            If c >= 0 Then
                If tint >= 0 Then buf(o + px) = Mix(c, tint, tk) Else buf(o + px) = c
            End If
        Next
    Next
End Sub

Private Function CsColor(ByVal t As Double) As Long
    If t < 0.5 Then CsColor = Mix(C_CS0, C_CS1, t * 2) Else CsColor = Mix(C_CS1, C_CS2, (t - 0.5) * 2)
End Function

Private Function Grass2(ByVal i As Long) As Long
    If sVD(i) Then Grass2 = C_NLOW Else Grass2 = Mix(C_G2, C_GN, sNight(i))
End Function

Private Sub Render()
    Dim camPos As Double, bi As Long, bpct As Double, psI As Long, ppct As Double, pY As Double
    Dim night As Double, cTop As Long, cHor As Long, cLow As Long, x As Long, y As Long, c As Long, o As Long, k As Long
    Dim H2 As Double, yTop As Long, fa As Long, fb As Long, ha As Double, hb As Double
    Dim clip As Long, xx As Double, dx As Double, camX As Double, camY As Double, n As Long, i As Long, cz As Double
    Dim z1 As Double, s1 As Double, s2 As Double, fog As Double, alt As Boolean, sn As Double
    Dim grass As Long, roadC As Long, rb As Long, laneC As Long, t As Double, v As Double
    Dim y0 As Long, y1 As Long, cx As Double, w As Double, rr As Double, l As Double, lx As Double, px As Long
    H2 = GH / 2
    camPos = PMod(rDist(0) - PZ, TL)
    bi = Int(camPos / SEGL)
    If bi >= NSEG Then bi = NSEG - 1
    bpct = (camPos - bi * SEGL) / SEGL
    psI = SegIdx(rDist(0))
    ppct = (PMod(rDist(0), TL) - psI * SEGL) / SEGL
    pY = sY1(psI) + (sY2(psI) - sY1(psI)) * ppct
    night = sNight(bi) + (sNight((bi + 1) Mod NSEG) - sNight(bi)) * bpct
    cTop = Mix(C_DTOP, C_NTOP, night)
    cHor = Mix(C_DHOR, C_NHOR, night)
    cLow = Mix(Mix(C_G2, C_DHOR, 0.5), C_NLOW, night)
    gHor = cHor
    ' sky
    For y = 0 To GH - 1
        If y < H2 Then c = Mix(cTop, cHor, y / H2) Else c = Mix(cHor, cLow, (y - H2) / H2)
        o = y * GW
        For x = 0 To GW - 1
            buf(o + x) = c
        Next
    Next
    ' stars
    If night > 0.05 Then
        For k = 0 To 69
            If Not ((Int(starX(k)) Mod 3) = 0 And (Int(gTime * 2 + starX(k)) Mod 7) = 0) Then
                x = Int(PMod(starX(k) - bgOff * 0.5, 256)) Mod GW
                o = starY(k) * GW + x
                buf(o) = Mix(buf(o), C_WHITE, night * starB(k))
            End If
        Next
    End If
    ' hills
    If night < 0.95 Then
        fa = Mix(C_HFAR, cHor, night)
        fb = Mix(C_HNEAR, cHor, MinD(1, night * 1.2))
        yTop = -Int(-H2) - 1
        For x = 0 To GW - 1
            ha = hillA(Int(PMod(x + bgOff * 1.2, 256)))
            hb = hillB(Int(PMod(x + bgOff * 2.4, 256)))
            For y = Int(H2 - ha) To yTop
                o = y * GW + x
                If night < 0.01 Then buf(o) = fa Else buf(o) = Mix(buf(o), fa, 1 - night)
            Next
            For y = Int(H2 - hb) To yTop
                o = y * GW + x
                If night < 0.01 Then buf(o) = fb Else buf(o) = Mix(buf(o), fb, 1 - night)
            Next
        Next
    End If
    ' road, back to front clipping
    clip = GH: xx = 0: dx = -(sCurve(bi) * bpct)
    camX = rX(0) * ROADW: camY = pY + CAMH
    For n = 0 To DRAWN - 1
        i = (bi + n) Mod NSEG
        If bi + n >= NSEG Then cz = camPos - TL Else cz = camPos
        nI(n) = i
        nClip(n) = clip
        z1 = i * SEGL - cz
        nZ(n) = z1
        If z1 > CAMD Then
            s1 = CAMD / z1: s2 = CAMD / (z1 + SEGL)
            p1s(n) = s1
            p1x(n) = GW / 2 - s1 * (camX - xx) * GW / 2
            p1y(n) = GH / 2 - s1 * (sY1(i) - camY) * GH / 2
            p1w(n) = s1 * ROADW * GW / 2
            p2s(n) = s2
            p2x(n) = GW / 2 - s2 * (camX - xx - dx) * GW / 2
            p2y(n) = GH / 2 - s2 * (sY2(i) - camY) * GH / 2
            p2w(n) = s2 * ROADW * GW / 2
        End If
        xx = xx + dx
        dx = dx + sCurve(i)
        If z1 > CAMD Then
            If p2y(n) < p1y(n) And p2y(n) < clip Then
                fog = (n / DRAWN) ^ 1.6
                If fog > 0.85 Then fog = 0.85
                alt = ((i \ 3) Mod 2) = 1
                sn = sNight(i)
                If alt Then grass = C_G1 Else grass = C_G2
                grass = Mix(Mix(grass, C_GN, sn), cHor, fog)
                If sVD(i) Then
                    t = (i Mod 40) / 40
                    v = 1 - Abs(2 * t - 1)
                    roadC = CsColor(v)
                    If alt Then roadC = Mix(roadC, C_BLACK, 0.12)
                    roadC = Mix(roadC, cHor, fog * 0.7)
                    If alt Then rb = C_WHITE Else rb = C_CSRB
                    rb = Mix(rb, cHor, fog * 0.7)
                Else
                    If alt Then roadC = C_R1 Else roadC = C_R2
                    roadC = Mix(Mix(roadC, C_RNIGHT, sn * 0.6), cHor, fog)
                    If alt Then rb = C_RB1 Else rb = C_RB2
                    rb = Mix(rb, cHor, fog)
                End If
                laneC = Mix(C_LN, cHor, fog)
                y0 = -Int(-(p2y(n) - 0.5)): If y0 < 0 Then y0 = 0
                y1 = -Int(-(p1y(n) - 0.5)): If y1 > clip Then y1 = clip
                For y = y0 To y1 - 1
                    t = (y + 0.5 - p2y(n)) / (p1y(n) - p2y(n))
                    cx = p2x(n) + (p1x(n) - p2x(n)) * t
                    w = p2w(n) + (p1w(n) - p2w(n)) * t
                    rr = w * 0.11: If rr < 0.5 Then rr = 0.5
                    If Not sVD(i) Then
                        o = y * GW
                        For x = 0 To GW - 1
                            buf(o + x) = grass
                        Next
                    End If
                    SpanRow y, cx - w - rr, cx - w, rb
                    SpanRow y, cx + w, cx + w + rr, rb
                    If sFin(i) Then
                        x = -Int(-(cx - w - 0.5)): If x < 0 Then x = 0
                        px = -Int(-(cx + w - 0.5)): If px > GW Then px = GW
                        o = y * GW
                        Do While x < px
                            If ((Int((x + 0.5 - (cx - w)) / (2 * w) * 8) + i) And 1) = 1 Then buf(o + x) = C_WHITE Else buf(o + x) = C_CHK
                            x = x + 1
                        Loop
                    Else
                        SpanRow y, cx - w, cx + w, roadC
                        If alt Then
                            l = w * 0.022: If l < 0.35 Then l = 0.35
                            lx = cx - w + 2 * w / 3
                            SpanRow y, lx - l, lx + l, laneC
                            lx = cx - w + 4 * w / 3
                            SpanRow y, lx - l, lx + l, laneC
                        End If
                    End If
                Next
                If y0 < clip Then clip = y0
            End If
        End If
    Next
    DrawEntities bi
    DrawPlayer psI, cHor
    Hud
End Sub

Private Sub AddEnt(ByVal kind As Long, ByVal idx As Long, ByVal z As Double, ByVal x As Double, ByVal bi As Long)
    Dim si As Long, n As Long
    si = Int(z / SEGL)
    If si >= NSEG Then si = NSEG - 1
    n = (si - bi + NSEG) Mod NSEG
    If n >= DRAWN Then Exit Sub
    entN(nEnt) = n: entK(nEnt) = kind: entI(nEnt) = idx: entZ(nEnt) = z: entX(nEnt) = x
    nEnt = nEnt + 1
End Sub

Private Sub DrawEntities(ByVal bi As Long)
    Dim r As Long, b As Long, k As Long, n As Long, e As Long, i As Long
    Dim sc As Double, w As Double, h As Double, sx As Double, pct As Double, ex As Double, ey As Double, u As Double
    Dim id As Long, fz As Boolean, xr As Long, yr As Long, wr As Long, hr As Long, bob As Double
    nEnt = 0
    For r = 1 To 5
        AddEnt 0, r, PMod(rDist(r), TL), rX(r), bi
    Next
    For b = 0 To NBOX - 1
        If bOn(b) Then AddEnt 1, b, bPos(b), bX(b), bi
    Next
    For k = 0 To 2
        If skOn(k) And skRes(k) = "" Then AddEnt 2, k, PMod(skDist(k), TL), skX(k), bi
    Next
    For n = DRAWN - 1 To 0 Step -1
        If nZ(n) > CAMD Then
            i = nI(n)
            sc = p1s(n)
            If sSpr1(i) >= 0 Then
                id = sSpr1(i)
                w = spW(id) * sK1(i) * SPX * sc * GW / 2: h = w * spH(id) / spW(id)
                sx = p1x(n) + sc * sOff1(i) * ROADW * GW / 2
                If sOff1(i) < 0 Then sx = sx - w
                Blit id, sx, p1y(n) - h, w, h, nClip(n), -1, 0
            End If
            If sSpr2(i) >= 0 Then
                id = sSpr2(i)
                w = spW(id) * sK2(i) * SPX * sc * GW / 2: h = w * spH(id) / spW(id)
                sx = p1x(n) + sc * sOff2(i) * ROADW * GW / 2
                If sOff2(i) < 0 Then sx = sx - w
                Blit id, sx, p1y(n) - h, w, h, nClip(n), -1, 0
            End If
            For e = 0 To nEnt - 1
                If entN(e) = n Then
                    pct = (entZ(e) - i * SEGL) / SEGL
                    sc = p1s(n) + (p2s(n) - p1s(n)) * pct
                    ex = p1x(n) + (p2x(n) - p1x(n)) * pct + sc * entX(e) * ROADW * GW / 2
                    ey = p1y(n) + (p2y(n) - p1y(n)) * pct
                    u = SPX * sc * GW / 2
                    If entK(e) = 0 Then
                        r = entI(e)
                        id = KartSprite(r)
                        w = spW(id) * u: h = spH(id) * u
                        fz = gFrozen And Not rFin(r)
                        If fz Then
                            Blit id, ex - w / 2, ey - h, w, h, nClip(n), C_ICE, 0.55
                            If w > 5 Then
                                xr = RoundH(ex - w / 2) - 1: yr = RoundH(ey - h) - 1: wr = RoundH(w) + 2: hr = RoundH(h) + 1
                                If yr < nClip(n) Then
                                    FillRect xr, yr, wr, 1, C_ICE
                                    FillRect xr, yr, 1, hr, C_ICE
                                    FillRect xr + wr - 1, yr, 1, hr, C_ICE
                                End If
                            End If
                        Else
                            Blit id, ex - w / 2, ey - h, w, h, nClip(n), -1, 0
                        End If
                        If rHitL(r) > 0 And w > 7 Then Txt "#REF!", ex - 9, ey - h - 7, C_RED, 1, C_WHITE
                    ElseIf entK(e) = 1 Then
                        id = SP_BOX + (Int(gTime * 3 + entX(e) * 3) And 1)
                        w = spW(id) * u * 1.1: h = w
                        bob = 0
                        If w > 4 Then bob = RoundH(Sin(gTime * 4 + entX(e) * 5) * w * 0.08)
                        Blit id, ex - w / 2, ey - h - w * 0.4 + bob, w, h, nClip(n), -1, 0
                    Else
                        id = SP_ORB + (Int(gTime * 12) And 1)
                        w = spW(id) * u * 1.3
                        Blit id, ex - w / 2, ey - w * 1.3, w, w, nClip(n), -1, 0
                    End If
                End If
            Next
        End If
    Next
End Sub

Private Function KartSprite(ByVal r As Long) As Long
    Dim v As Long
    If rSpin(r) > 0 Then
        v = 1 + (Int(gTime * 14) And 1)
    ElseIf rSteer(r) < 0 Then
        v = 1
    ElseIf rSteer(r) > 0 Then
        v = 2
    Else
        v = 0
    End If
    KartSprite = r * 3 + v
End Function

Private Sub DrawPlayer(ByVal psI As Long, ByVal cHor As Long)
    Dim id As Long, bump As Long, fy As Long, kx As Long, ky As Long, i As Long, sx As Long, sy As Long
    id = KartSprite(0)
    bump = 0
    If Not sVD(psI) And Abs(rX(0)) > 1 And rSpd(0) > 500 Then bump = Int(gTime * 16) And 1
    fy = 0
    If pFall > 0 Then fy = RoundH(pFall * pFall * 21)
    kx = RoundH(GW / 2 - spW(id) / 2)
    ky = GH - spH(id) - 1 + bump + fy
    If Not sVD(psI) And pFall <= 0 Then FillRect kx + 1, ky + spH(id) - 1, spW(id) - 2, 2, Mix(Grass2(psI), C_BLACK, 0.45)
    Blit id, kx, ky, spW(id), spH(id), GH, -1, 0
    If rBoost(0) > 0 Or (speedVal > 250 And rSpd(0) > BASESPD * 1.3) Then
        For i = 1 To 5
            If Rnd < 0.5 Then sx = Int(Rnd * 12) Else sx = GW - 1 - Int(Rnd * 12)
            sy = 24 + Int(Rnd * 19)
            FillRect sx, sy, 1, 2 + Int(Rnd * 3), Mix(C_WHITE, cHor, 0.3)
        Next
    End If
End Sub

Private Sub Hud()
    Dim pos As Long, ps As String, s As String, bx As Long, k As Long, sc As Long, n As Long, blink As Boolean
    If gState = 0 Then
        Txt "CELL KART", GW / 2 - TW("CELL KART", 2) / 2, 6, C_YEL, 2, C_K1B
        Txt "DOUBLE-CLICK START", GW / 2 - TW("DOUBLE-CLICK START", 1) / 2, 19, C_WHITE, 1, C_K1B
        Exit Sub
    End If
    pos = gPlace(0) + 1
    ps = UCase$(OrdS(pos))
    If pos = 1 Then
        Txt ps, 2, 2, C_YEL, 2, C_K1B
    Else
        Txt ps, 2, 2, C_WHITE, 2, C_K1B
    End If
    Txt "/6", 4 + TW(ps, 2), 7, C_WHITE, 1, C_K1B
    s = "LAP " & LapOf(0) & "/" & gLaps
    Txt s, GW - TW(s, 1) - 2, 2, C_WHITE, 1, C_K1B
    If rFin(0) Then s = FmtT(rFt(0)) Else s = FmtT(raceT)
    Txt s, GW - TW(s, 1) - 2, 9, C_WHITE, 1, C_K1B
    bx = GW \ 2 - 5
    If rItem(0) > 0 Then
        FillRect bx, 2, 11, 11, C_WHITE
        FillRect bx + 1, 3, 9, 9, C_SLOT
        If rItem(0) = 1 Then
            Blit SP_ORB, bx + 3, 5, 5, 5, GH, -1, 0
        Else
            FillRect bx + 5, 4, 1, 5, C_YEL
            FillRect bx + 3, 8, 5, 1, C_YEL
            FillRect bx + 4, 9, 3, 1, C_YEL
            FillRect bx + 5, 10, 1, 1, C_YEL
        End If
    End If
    For k = 0 To 2
        If skOn(k) And skRes(k) = "" And skTgt(k) = 0 Then
            If (Int(gTime * 6) And 1) = 1 Then
                If skEta(k) < 10 Then s = "! " & Format(skEta(k), "0.0") & " !" Else s = "! !"
                If rItem(0) > 0 Then n = 15 Else n = 4
                Txt s, GW / 2 - TW(s, 1) / 2, n, C_RED, 1, C_WHITE
            End If
            Exit For
        End If
    Next
    If gState = 1 Then
        n = -Int(-cdT)
        If n > 0 And n <= 3 Then Txt CStr(n), GW / 2 - 4, 12, C_YEL, 3, C_K1B
    End If
    blink = (Int(gTime * 2) And 1) = 1
    If pFall > 0 Then
        Txt "#FALL!", GW / 2 - TW("#FALL!", 2) / 2, 13, C_RED, 2, C_WHITE
        If blink Then Txt "CTRL+Z TO UNDO", GW / 2 - TW("CTRL+Z TO UNDO", 1) / 2, 27, C_WHITE, 1, C_K1B
    ElseIf msgBigT > 0 Then
        If msgBig = "#REF!" Or msgBig = "GO!" Then sc = 3 Else sc = 2
        If msgBig = "#REF!" Then
            Txt msgBig, GW / 2 - TW(msgBig, sc) / 2, 13, C_RED, sc, C_K1B
        Else
            Txt msgBig, GW / 2 - TW(msgBig, sc) / 2, 13, C_YEL, sc, C_K1B
        End If
    ElseIf gFrozen And (Int(gTime * 1.5) And 1) = 1 Then
        Txt "PANES FROZEN", GW / 2 - TW("PANES FROZEN", 1) / 2, 14, C_ICE, 1, C_K1B
    End If
    If msgSmallT > 0 Then Txt msgSmall, GW / 2 - TW(msgSmall, 1) / 2, 28, C_WHITE, 1, C_K1B
End Sub

' =====================================================================
'  Output: palette lookup and cell writes
' =====================================================================

Private Function Nearest(ByVal c As Long) As Integer
    Dim r As Long, g As Long, b As Long, i As Long, best As Long, bd As Double, d As Double, rm As Double
    Dim dr As Long, dg As Long, db As Long
    r = c And 255: g = (c \ 256) And 255: b = (c \ 65536) And 255
    bd = 1E+30: best = 1
    For i = 1 To NPAL
        dr = r - palR(i): dg = g - palG(i): db = b - palB(i)
        rm = (r + palR(i)) / 2
        d = (2 + rm / 256) * dr * dr + 4 * dg * dg + (2 + (255 - rm) / 256) * db * db
        If d < bd Then
            bd = d
            best = i
        End If
    Next
    Nearest = best
End Function

Private Sub ForceFullFrame()
    Dim i As Long
    For i = 0 To NPIX - 1
        curIdx(i) = -1
    Next
End Sub

Private Sub WriteFrame()
    Dim i As Long, c As Long, q As Long, idx As Long, y As Long, x As Long, ymin As Long, ymax As Long, fv() As Variant
    ymin = GH: ymax = -1
    For i = 0 To NPIX - 1
        c = buf(i)
        q = ((c And &HF8&) \ 8) Or ((c And &HF800&) \ 64) Or ((c And &HF80000) \ 512)
        idx = lut(q)
        If idx = 0 Then
            idx = Nearest(c)
            lut(q) = idx
        End If
        If idx <> curIdx(i) Then
            curIdx(i) = idx
            y = i \ GW
            If y < ymin Then ymin = y
            If y > ymax Then ymax = y
        End If
    Next
    If ymax < 0 Then Exit Sub
    ReDim fv(1 To ymax - ymin + 1, 1 To GW)
    For y = ymin To ymax
        For x = 0 To GW - 1
            fv(y - ymin + 1, x + 1) = curIdx(y * GW + x)
        Next
    Next
    On Error Resume Next
    wsRace.Range(wsRace.Cells(ROW0 + ymin, COL0), wsRace.Cells(ROW0 + ymax, COL0 + GW - 1)).Value = fv
End Sub

Private Sub ClearShadow()
    Dim i As Long
    For i = 0 To 255
        shadow(i) = Chr$(1)
    Next
End Sub

Private Sub SetP(ByVal row As Long, ByVal col As Long, ByVal v As Variant)
    Dim kk As Long, s As String
    kk = (row - PR_RACE) * 4 + col
    s = CStr(v)
    If shadow(kk) = s Then Exit Sub
    shadow(kk) = s
    wsRace.Cells(row, PC0 + col).Value = v
End Sub

Private Function StatusOf(ByVal r As Long) As String
    If r = 0 And pFall > 0 Then
        StatusOf = "Fell off"
    ElseIf rSpin(r) > 0 Then
        StatusOf = "#REF!"
    ElseIf gFrozen And r > 0 And Not rFin(r) Then
        StatusOf = "Frozen"
    ElseIf rFin(r) Then
        StatusOf = FmtT(rFt(r))
    ElseIf rBoost(r) > 0 Then
        StatusOf = "Boost"
    ElseIf r = 0 And speedVal <> 100 Then
        StatusOf = "SPEED " & speedVal
    Else
        StatusOf = ""
    End If
End Function

Private Sub WritePanel()
    Dim i As Long, r As Long, row As Long, s As String, best As Double
    On Error Resume Next
    SetP PR_LAP, 1, LapOf(0) & " / " & gLaps
    SetP PR_LAP, 3, OrdS(gPlace(0) + 1) & " of 6"
    If rFin(0) Then
        SetP PR_TIME, 1, FmtT(rFt(0))
    Else
        SetP PR_TIME, 1, FmtT(raceT)
    End If
    SetP PR_TIME, 3, CLng(rSpd(0) / BASESPD * 120)
    If rItem(0) = 1 Then
        s = "Seeker. Space to fire"
    ElseIf rItem(0) = 2 Then
        s = "Fill Down boost. Space"
    Else
        s = "(none)"
    End If
    SetP PR_ITEM, 1, s
    For i = 0 To 5
        r = gRank(i)
        row = PR_RACERS + 2 * i
        SetP row, 0, i + 1
        SetP row, 1, rNm(r)
        If rFin(r) Then
            SetP row, 2, "Done"
        Else
            SetP row, 2, LapOf(r)
        End If
        SetP row, 3, StatusOf(r)
    Next
    For i = 0 To 2
        row = PR_SEEK + 2 * i
        If skOn(i) Then
            SetP row, 0, "Seeker " & skId(i)
            SetP row, 1, skFrom(i)
            If skRes(i) <> "" Then
                SetP row, 3, skRes(i)
            Else
                SetP row, 3, Format(skEta(i), "0.0") & " s"
            End If
        Else
            SetP row, 0, ""
            SetP row, 1, ""
            SetP row, 3, ""
        End If
    Next
    SetP PR_MSG, 0, gMsg
    SetP PR_CHEAT, 1, gCheat(0) + gCheat(1) + gCheat(2) + gCheat(3) + gCheat(4)
    best = BestTime(2)
    If best > 0 Then
        SetP PR_CHEAT, 3, FmtT(best)
    Else
        SetP PR_CHEAT, 3, "(none yet)"
    End If
End Sub

Private Sub WriteTarget(ByVal k As Long)
    Dim s As String
    If skOn(k) Then s = rNm(skTgt(k)) Else s = ""
    skShown(k) = s
    On Error Resume Next
    wsRace.Cells(PR_SEEK + 2 * k, PC0 + 2).Value = s
End Sub

Private Function BestTime(ByVal col As Long) As Double
    On Error Resume Next
    BestTime = CDbl(ThisWorkbook.Worksheets(DATA_SHEET).Cells(4, col).Value)
End Function

' =====================================================================
'  Input: keys and cells
' =====================================================================

Private Sub ReadKeys()
    Dim sp As Boolean, z As Boolean, t As Double
    If gAuto Then Exit Sub
    If gIsMac Then
        t = Timer
        kLeft = (t - gMacL) >= 0 And (t - gMacL) < 0.2
        kRight = (t - gMacR) >= 0 And (t - gMacR) < 0.2
        kDown = (t - gMacD) >= 0 And (t - gMacD) < 0.2
        kUp = False
        Exit Sub
    End If
    If gKeysOff Then Exit Sub
    On Error GoTo NoKeys
    kLeft = CKWin.KeyDown(37)
    kRight = CKWin.KeyDown(39)
    kUp = CKWin.KeyDown(38)
    kDown = CKWin.KeyDown(40)
    sp = CKWin.KeyDown(32)
    If sp And Not gSpPrev Then gItemReq = True
    gSpPrev = sp
    z = CKWin.KeyDown(17) And CKWin.KeyDown(90)
    If z And Not gZPrev Then gUndoReq = True
    gZPrev = z
    Exit Sub
NoKeys:
    gKeysOff = True
    gAutoGas = True
    Msg "Keyboard reading is not available here. Gas is automatic; use ITEM and UNDO."
End Sub

Private Function ReadLaps() As Long
    Dim v As Variant, n As Long
    On Error Resume Next
    n = 3
    v = wsRace.Cells(PR_SPEED, PC0 + 3).Value
    If Not IsError(v) Then
        If IsNumeric(v) And Not IsEmpty(v) Then n = Clamp(Int(CDbl(v) + 0.5), 1, 9)
    End If
    ReadLaps = n
    gLapsSeen = n
End Function

Private Sub ReadSpeedCell()
    Dim v As Variant
    On Error Resume Next
    speedVal = 100
    v = wsRace.Cells(PR_SPEED, PC0 + 1).Value
    If IsError(v) Then Exit Sub
    If IsEmpty(v) Then Exit Sub
    If Not IsNumeric(v) Then Exit Sub
    speedVal = Clamp(Int(CDbl(v) + 0.5), 0, 999)
    gBadSpeed = False
End Sub

Private Function FindRacer(ByVal s As String) As Long
    Dim i As Long, q As String
    FindRacer = -1
    q = LCase$(Trim$(s))
    If Left$(q, 1) = "=" Then q = Mid$(q, 2)
    If q = "" Then Exit Function
    For i = 0 To 5
        If LCase$(rNm(i)) = q Then
            FindRacer = i
            Exit Function
        End If
    Next
    For i = 0 To 5
        If Left$(LCase$(rNm(i)), Len(q)) = q Then
            FindRacer = i
            Exit Function
        End If
    Next
End Function

Private Sub ReadCells()
    Dim v As Variant, nv As Long, k As Long, s As String, r As Long, fp As Boolean, cellC As Object, d As Double
    On Error Resume Next
    ' SPEED is a cell
    Set cellC = wsRace.Cells(PR_SPEED, PC0 + 1)
    v = cellC.Value
    If IsError(v) Or IsEmpty(v) Or Not IsNumeric(v) Then
        If Not gBadSpeed Then
            gBadSpeed = True
            Msg "#VALUE! SPEED needs a number, or a formula like =500+499."
        End If
    Else
        gBadSpeed = False
        d = CDbl(v)
        nv = Clamp(Int(d + 0.5), 0, 999)
        If nv <> speedVal Then
            If nv > 100 And nv > speedVal Then gCheat(0) = gCheat(0) + 1
            speedVal = nv
            If nv > 100 Then
                Msg "SPEED set to " & nv & ". That is a cheat, and it is noted."
            ElseIf nv = 0 Then
                Msg "SPEED is 0. You will not be going anywhere."
            Else
                Msg "SPEED set to " & nv & "."
            End If
        End If
        If d > 999 And Not cellC.HasFormula Then
            cellC.Value = 999
            Msg "SPEED tops out at 999. Still a cheat."
        End If
    End If
    ' LAPS applies from the next race
    v = wsRace.Cells(PR_SPEED, PC0 + 3).Value
    If Not IsError(v) Then
        If IsNumeric(v) And Not IsEmpty(v) Then
            nv = Clamp(Int(CDbl(v) + 0.5), 1, 9)
            If nv <> gLapsSeen Then
                gLapsSeen = nv
                Msg "LAPS set to " & nv & ". It applies from the next race."
            End If
        End If
    End If
    ' the Seekers table
    For k = 0 To 2
        s = ""
        v = wsRace.Cells(PR_SEEK + 2 * k, PC0 + 2).Value
        If Not IsError(v) Then s = Trim$(CStr(v))
        If s <> skShown(k) Then
            r = FindRacer(s)
            If skOn(k) And skRes(k) = "" Then
                If r < 0 Then
                    Msg "#NAME? No racer called """ & Left$(s, 20) & """. Pick one from the list."
                ElseIf r <> skTgt(k) Then
                    skTgt(k) = r
                    gCheat(2) = gCheat(2) + 1
                    If r = 0 Then
                        Msg "Seeker " & skId(k) & " now targets you. Bold choice."
                    Else
                        Msg "Seeker " & skId(k) & " now targets " & rNm(r) & "."
                    End If
                End If
                WriteTarget k
            ElseIf skOn(k) Then
                Msg "That seeker already landed."
                WriteTarget k
            ElseIf s = "" Then
                skShown(k) = ""
            ElseIf r < 0 Then
                Msg "#NAME? No racer called """ & Left$(s, 20) & """."
                WriteTarget k
            ElseIf gState <> 2 Then
                Msg "Insert a seeker row once the race is on."
                WriteTarget k
            ElseIf FireSeeker(-1, r, "Insert", k) Then
                gCheat(4) = gCheat(4) + 1
                Msg "Inserted a seeker row aimed at " & rNm(r) & ". Change its Target cell if you like."
            End If
        End If
    Next
    ' Freeze Panes freezes the other racers
    If gAuto Then Exit Sub
    fp = gFrozen
    If ActiveWorkbook Is ThisWorkbook Then fp = ActiveWindow.FreezePanes
    If fp <> gFrozen Then
        gFrozen = fp
        If gFrozen Then
            gCheat(1) = gCheat(1) + 1
            Msg "Freeze Panes: every other racer is stuck. Unfreeze Panes to let them go."
        Else
            Msg "Panes unfrozen."
        End If
    End If
End Sub

' =====================================================================
'  Results
' =====================================================================

Private Sub ShowResults()
    Dim ws As Object, ds As Object, est(0 To 5) As Double, ord(0 To 5) As Long, i As Long, j As Long, t As Long
    Dim place As Long, n As Long, clean As Boolean, s As String, row As Long, b As Double
    On Error Resume Next
    For i = 0 To 5
        ord(i) = gRank(i)
        If rFin(gRank(i)) Then
            est(gRank(i)) = rFt(gRank(i))
        Else
            est(gRank(i)) = raceT + MaxD(0, gLaps * TL - rDist(gRank(i))) / (BASESPD * rSkill(gRank(i)) * 0.97)
        End If
    Next
    For i = 1 To 5
        j = i
        Do While j > 0
            If est(ord(j)) < est(ord(j - 1)) Then
                t = ord(j): ord(j) = ord(j - 1): ord(j - 1) = t
                j = j - 1
            Else
                Exit Do
            End If
        Loop
    Next
    n = gCheat(0) + gCheat(1) + gCheat(2) + gCheat(3) + gCheat(4)
    clean = (n = 0)
    For i = 0 To 5
        If ord(i) = 0 Then place = i + 1
    Next
    Set ds = ThisWorkbook.Worksheets(DATA_SHEET)
    If clean Then
        b = BestTime(1)
        If b <= 0 Or rFt(0) < b Then ds.Cells(4, 1).Value = rFt(0)
    End If
    b = BestTime(2)
    If b <= 0 Or rFt(0) < b Then ds.Cells(4, 2).Value = rFt(0)
    Set ws = ThisWorkbook.Worksheets(RESULTS_SHEET)
    If place = 1 Then s = "You won" Else s = "You finished " & OrdS(place)
    If clean Then s = s & ", clean." Else s = s & ", with cheats."
    ws.Cells(1, 1).Value = s
    For i = 0 To 5
        row = RES_TABLE + i
        ws.Cells(row, 1).Value = i + 1
        ws.Cells(row, 2).Value = rNm(ord(i))
        If rFin(ord(i)) Then
            ws.Cells(row, 3).Value = FmtT(est(ord(i)))
        Else
            ws.Cells(row, 3).Value = FmtT(est(ord(i))) & " (est.)"
        End If
        If ord(i) = 0 Then
            If clean Then
                ws.Cells(row, 4).Value = "Clean race"
            ElseIf n = 1 Then
                ws.Cells(row, 4).Value = "1 cheat used"
            Else
                ws.Cells(row, 4).Value = n & " cheats used"
            End If
        Else
            ws.Cells(row, 4).Value = ""
        End If
    Next
    For i = 0 To 4
        ws.Cells(RES_CHEATS + i, 3).Value = gCheat(i)
    Next
    b = BestTime(1)
    If b > 0 Then ws.Cells(RES_BEST, 3).Value = FmtT(b) Else ws.Cells(RES_BEST, 3).Value = "(none yet)"
    b = BestTime(2)
    If b > 0 Then ws.Cells(RES_BEST + 1, 3).Value = FmtT(b) Else ws.Cells(RES_BEST + 1, 3).Value = "(none yet)"
    Msg "Results are on the Results sheet. Double-click Race again to go again."
    If Not gAuto Then
        ws.Activate
        ws.Cells(RES_BTN, 1).Select
    End If
End Sub

' =====================================================================
'  Self-test (used by the build to check the engine in LibreOffice)
' =====================================================================

Private Sub AutoPilot()
    Dim ah As Long, tx As Double
    ah = SegIdx(rDist(0) + SEGL * 10)
    tx = Clamp(-sCurve(ah) * 0.1, -0.5, 0.5)
    If autoFall And sVD(SegIdx(rDist(0))) Then tx = 2
    kLeft = rX(0) > tx + 0.04
    kRight = rX(0) < tx - 0.04
    kUp = True
    kDown = False
End Sub

' mode 0: clean race on autopilot. mode 1: also tries every cheat.
' Returns a one-line summary; renders a frame every few seconds into the
' grid and copies it to the Data sheet (rows 2001 on: RGB, rows 6001 on: palette).
Public Function CK_SelfTest(ByVal mode As Long, ByVal seconds As Double, ByVal shots As Long) As String
    Dim dt As Double, total As Long, every As Long, s As Long, shot As Long, stage As String, t As Double
    Dim ds As Object, fv() As Variant, iv() As Variant, i As Long, didIns As Boolean, didSpd As Boolean, didFz As Boolean
    On Error GoTo Fail
    stage = "load"
    LoadData
    Set wsRace = ThisWorkbook.Worksheets(RACE_SHEET)
    Set ds = ThisWorkbook.Worksheets(DATA_SHEET)
    gAuto = True: gIsMac = False: gKeysOff = True: gAutoGas = False
    Rnd -1
    Randomize 7
    stage = "newrace"
    ReadSpeedCell
    NewRace True
    ClearShadow
    ForceFullFrame
    dt = 1 / 30
    total = CLng(seconds / dt)
    If shots > 0 Then every = total \ shots Else every = 0
    autoFall = False: autoFell = 0
    For s = 1 To total
        t = s * dt
        stage = "step " & s
        AutoPilot
        If mode = 1 Then
            If Not didSpd And t > 6 Then
                didSpd = True
                wsRace.Cells(PR_SPEED, PC0 + 1).Value = 999
                ReadCells
            End If
            If Not didIns And t > 9 Then
                didIns = True
                wsRace.Cells(PR_SEEK, PC0 + 2).Value = "Piv"
                ReadCells
            End If
            If Not didFz And t > 12 Then
                didFz = True
                gFrozen = True
                gCheat(1) = gCheat(1) + 1
            End If
            If gFrozen And t > 15 Then gFrozen = False
            If sVD(SegIdx(rDist(0))) And autoFell = 0 Then autoFall = True
            If autoFall And pFall > 0.5 Then
                autoFall = False
                autoFell = 1
                DoUndo
            End If
            If rItem(0) > 0 Then FireItem
        End If
        UpdateGame dt
        If every > 0 Then
            If s Mod every = 0 And shot < shots Then
                stage = "render " & shot
                Render
                WriteFrame
                ReDim fv(1 To GH, 1 To GW): ReDim iv(1 To GH, 1 To GW)
                For i = 0 To NPIX - 1
                    fv(i \ GW + 1, (i Mod GW) + 1) = buf(i)
                    iv(i \ GW + 1, (i Mod GW) + 1) = curIdx(i)
                Next
                ds.Range(ds.Cells(2001 + shot * GH, 1), ds.Cells(2000 + (shot + 1) * GH, GW)).Value = fv
                ds.Range(ds.Cells(6001 + shot * GH, 1), ds.Cells(6000 + (shot + 1) * GH, GW)).Value = iv
                shot = shot + 1
            End If
        End If
        If gState = 3 And doneT > 2.6 Then Exit For
    Next
    stage = "panel"
    WritePanel
    If gState = 3 Then ShowResults
    CK_SelfTest = "ok state=" & gState & " t=" & Format(raceT, "0.0") & " place=" & (gPlace(0) + 1) & _
        " lap=" & LapOf(0) & " dist=" & Format(rDist(0), "0") & " cheats=" & gCheat(0) & "," & gCheat(1) & "," & _
        gCheat(2) & "," & gCheat(3) & "," & gCheat(4) & " shots=" & shot & " fin=" & rFin(0) & _
        " ft=" & Format(rFt(0), "0.0") & " order=" & rNm(gRank(0)) & ">" & rNm(gRank(1)) & ">" & rNm(gRank(2)) & _
        ">" & rNm(gRank(3)) & ">" & rNm(gRank(4)) & ">" & rNm(gRank(5)) & " msg=" & gMsg
    gAuto = False
    Exit Function
Fail:
    CK_SelfTest = "FAIL at " & stage & ": " & Err.Number & " " & Err.Description
    gAuto = False
End Function

' Runs the real race loop for a few frames, then stops (used by the build's checks).
Public Function CK_LoopTest(ByVal frames As Long) As String
    gTestFrames = frames
    CK_Start
    CK_LoopTest = "ok running=" & gRunning & " state=" & gState & " msg=" & gMsg & " keysOff=" & gKeysOff & _
        " noQpc=" & gNoQpc & " left=" & gTestFrames
End Function

' Renders the title frame into the grid (the build stores it in the file).
Public Function CK_TitleFrame() As String
    On Error GoTo Fail
    LoadData
    Set wsRace = ThisWorkbook.Worksheets(RACE_SHEET)
    gAuto = True
    speedVal = 100
    NewRace False
    gTime = 0
    ForceFullFrame
    Render
    WriteFrame
    gAuto = False
    CK_TitleFrame = "ok"
    Exit Function
Fail:
    CK_TitleFrame = "FAIL " & Err.Number & " " & Err.Description
    gAuto = False
End Function
