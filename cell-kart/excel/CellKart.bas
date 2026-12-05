Attribute VB_Name = "CellKart"
'
' Cell Kart for Excel
' An original kart racer drawn in spreadsheet cells. Every pixel of the 160 x 90
' track view is a cell holding a palette number, and conditional formatting
' paints it. The race table under the track is live: speed is a cell.
'
' Double-click START on the Race sheet (or run CK_Start) to race.
' Windows: Left/Right steer, Up gas, Down brake, Space item, Ctrl+Z undo, Esc stop.
' Mac: gas is automatic; Left/Right steer, Down brake, or double-click ITEM / UNDO.
'
' Cheats are spreadsheet moves: type 999 in your speed cell (or 0 in a rival's),
' use View > Freeze Panes, change a seeker row's target, or Ctrl+Z after a fall.
'
' Track, sprite, sky and palette data live on the hidden Data sheet. build_xlsm.py
' generates them and fills in the constants block below.
'
Option Explicit

'@@CONSTS@@

' ---------- engine constants ----------
Private Const SEGL As Double = 200
Private Const ROADW As Double = 1000
Private Const CAMH As Double = 929
Private Const PZ As Double = 1429
Private Const FOC As Double = 80
Private Const GROUNDY As Long = 86
Private Const DRAWN As Long = 130
Private Const BASESPD As Double = 9500
Private Const SEEKSPD As Double = 7600
Private Const KMH As Double = 150
Private Const HISTN As Long = 90
Private Const RAILH As Double = 300
Private Const RAILT As Double = 62
Private Const LANEMAX As Double = 0.6
Private Const FALLX As Double = 0.95

' ---------- loaded data ----------
Private gLoaded As Boolean
Private NSEG As Long, TL As Double, NBOX As Long, NCOIN As Long, NSPR As Long
Private sCurve() As Double, sY1() As Double, sY2() As Double, sRailL() As Boolean, sRailR() As Boolean
Private sFlag() As Long, sCol() As Long, sMapX() As Long, sMapY() As Long
Private sSpr1() As Long, sOff1() As Double, sK1() As Double, sYo1() As Double
Private sSpr2() As Long, sOff2() As Double, sK2() As Double, sYo2() As Double
Private sOver() As Long, sOverK() As Double
Private bPos() As Double, bX() As Double, bOn() As Boolean, bT() As Double
Private cPos() As Double, cX() As Double, cOn() As Boolean, cT() As Double
Private spW() As Long, spH() As Long, spAX() As Double, spAY() As Double, spMode() As Long, spO() As Long, spPx() As Long
Private spEX1() As Double, spEY1() As Double, spEX2() As Double, spEY2() As Double
Private skyPx() As Long
Private NPAL As Long, palR() As Long, palG() As Long, palB() As Long, lut() As Integer
Private b64(0 To 127) As Long

' ---------- frame ----------
Private buf() As Long, curIdx() As Integer, rowDirty() As Boolean
Private nI() As Long, nZ() As Double, nClip() As Long
Private p1s() As Double, p1x() As Double, p1y() As Double, p1w() As Double
Private p2s() As Double, p2x() As Double, p2y() As Double, p2w() As Double
Private entN(0 To 63) As Long, entK(0 To 63) As Long, entI(0 To 63) As Long
Private entZ(0 To 63) As Double, entX(0 To 63) As Double, nEnt As Long
Private cc(0 To 5) As Long

' ---------- racers (0 is you) ----------
Private rNm(0 To 5) As String, rCol(0 To 5) As Long
Private rDist(0 To 5) As Double, rX(0 To 5) As Double, rSpd(0 To 5) As Double
Private rLane(0 To 5) As Double, rSkill(0 To 5) As Double, rOver(0 To 5) As Long
Private rItem(0 To 5) As Long, rItemT(0 To 5) As Double, rSpin(0 To 5) As Double
Private rHitL(0 To 5) As Double, rBoost(0 To 5) As Double, rFall(0 To 5) As Double
Private rFin(0 To 5) As Boolean, rFt(0 To 5) As Double, rPrev(0 To 5) As Double, rSteer(0 To 5) As Long
Private pFall As Double, pFall0 As Double, pFallX As Double, pSteerV As Double, pScrape As Double, rCoins As Long
Private gRank(0 To 5) As Long, gPlace(0 To 5) As Long

' ---------- seekers: the seeker rows of the race table ----------
Private skOn(0 To 2) As Boolean, skFrom(0 To 2) As String, skTgt(0 To 2) As Long
Private skDist(0 To 2) As Double, skX(0 To 2) As Double, skHit(0 To 2) As Double
Private skRes(0 To 2) As String, skShown(0 To 2) As String, skRowOn(0 To 2) As Integer

' ---------- race state ----------
Private gState As Long   ' 0 title, 1 countdown, 2 racing, 3 finished
Private raceT As Double, cdT As Double, doneT As Double, gTime As Double, bgOff As Double, histT As Double
Private gFrozen As Boolean, gLaps As Long, gFlagShown As Integer
Private gCheat(0 To 4) As Long   ' your speed edits, Freeze Panes, seeker redirects, undos, rivals' speed edits
Private msgBig As Long, msgBigT As Double, msgSmall As Long, msgSmallT As Double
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
Private gLapsSeen As Long
Private tSh(0 To 79) As String, rowRacer(0 To 5) As Long, msgShown As String
Private autoFall As Boolean, autoFell As Long
Private gNoQpc As Boolean, gTestFrames As Long

' =====================================================================
'  Public entry points
' =====================================================================

' Runs when the workbook opens: draws the title frame and fills the table.
Public Sub CK_Open()
    On Error Resume Next
    LoadData
    Set wsRace = ThisWorkbook.Worksheets(RACE_SHEET)
    NewRace False
    ClearShadow
    ForceFullFrame
    Render
    WriteFrame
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
                If gState = 3 And doneT > 3 Then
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
    r = Target.Row: c = Target.Column - COL0
    If r = BTNROW Then
        If c >= BC_START And c < BC_ITEM Then
            CK_DoubleClick = True
            QueueStart
        ElseIf c >= BC_ITEM And c < BC_LAPS Then
            CK_DoubleClick = True
            If Not gRunning Then
                Msg "Start the race first: double-click START."
                WritePanel
            ElseIf c < BC_UNDO Then
                gItemReq = True
            Else
                gUndoReq = True
            End If
        End If
        Exit Function
    End If
    If r >= ROW0 And r < ROW0 + GH And c >= 0 And c < GW Then
        CK_DoubleClick = True
        If Not gRunning Then QueueStart
    End If
End Function

' Double-click handler for the Results sheet.
Public Function CK_ResultsDoubleClick(ByVal Target As Object) As Boolean
    Dim i As Long
    On Error Resume Next
    If Target.Row <> RES_BTN Then Exit Function
    If Target.Column > 4 Then Exit Function
    CK_ResultsDoubleClick = True
    If Target.Column >= 3 Then
        For i = 0 To 5
            rOver(i) = -1
        Next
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

' Unpacks a sprite or sky row: two base-64 characters per pixel, 12-bit RGB, 0 is clear.
Private Sub DecodePx(ByVal s As String, ByVal n As Long, ByVal o As Long, arr() As Long)
    Dim p As Long, k As Long, v As Long, r As Long, g As Long, b As Long
    p = 1
    For k = 0 To n - 1
        v = b64(AscW(Mid$(s, p, 1)) And 127) * 64 + b64(AscW(Mid$(s, p + 1, 1)) And 127)
        p = p + 2
        If v = 0 Then
            arr(o + k) = -1
        Else
            r = (v \ 256) * 17: g = ((v \ 16) And 15) * 17: b = (v And 15) * 17
            arr(o + k) = r + g * 256& + b * 65536
        End If
    Next
End Sub

Private Sub LoadData()
    Dim ds As Object, v As Variant, i As Long, j As Long, n As Long, o As Long, a As String
    If gLoaded Then Exit Sub
    Set ds = ThisWorkbook.Worksheets(DATA_SHEET)
    a = B64CHARS
    For i = 1 To 64
        b64(AscW(Mid$(a, i, 1))) = i - 1
    Next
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
    NSPR = CLng(ds.Cells(3, 3).Value)
    NCOIN = CLng(ds.Cells(3, 4).Value)
    TL = NSEG * SEGL
    ' item cells (rows 5, 6) and coins (rows 7, 8)
    ReDim bPos(0 To NBOX - 1): ReDim bX(0 To NBOX - 1): ReDim bOn(0 To NBOX - 1): ReDim bT(0 To NBOX - 1)
    v = ds.Range(ds.Cells(5, 1), ds.Cells(6, NBOX)).Value
    For i = 0 To NBOX - 1
        bPos(i) = v(1, i + 1): bX(i) = v(2, i + 1): bOn(i) = True
    Next
    ReDim cPos(0 To NCOIN - 1): ReDim cX(0 To NCOIN - 1): ReDim cOn(0 To NCOIN - 1): ReDim cT(0 To NCOIN - 1)
    v = ds.Range(ds.Cells(7, 1), ds.Cells(8, NCOIN)).Value
    For i = 0 To NCOIN - 1
        cPos(i) = v(1, i + 1): cX(i) = v(2, i + 1): cOn(i) = True
    Next
    ' track: one row per segment from row 11, columns A to W
    ReDim sCurve(0 To NSEG - 1): ReDim sY1(0 To NSEG - 1): ReDim sY2(0 To NSEG - 1)
    ReDim sRailL(0 To NSEG - 1): ReDim sRailR(0 To NSEG - 1): ReDim sFlag(0 To NSEG - 1)
    ReDim sCol(0 To NSEG * 6 - 1): ReDim sMapX(0 To NSEG - 1): ReDim sMapY(0 To NSEG - 1)
    ReDim sSpr1(0 To NSEG - 1): ReDim sOff1(0 To NSEG - 1): ReDim sK1(0 To NSEG - 1): ReDim sYo1(0 To NSEG - 1)
    ReDim sSpr2(0 To NSEG - 1): ReDim sOff2(0 To NSEG - 1): ReDim sK2(0 To NSEG - 1): ReDim sYo2(0 To NSEG - 1)
    ReDim sOver(0 To NSEG - 1): ReDim sOverK(0 To NSEG - 1)
    v = ds.Range(ds.Cells(11, 1), ds.Cells(10 + NSEG, 23)).Value
    For i = 0 To NSEG - 1
        sCurve(i) = v(i + 1, 1): sY1(i) = v(i + 1, 2): sY2(i) = v(i + 1, 3)
        sRailL(i) = (v(i + 1, 4) <> 0): sRailR(i) = (v(i + 1, 5) <> 0): sFlag(i) = v(i + 1, 6)
        For j = 0 To 5
            sCol(i * 6 + j) = v(i + 1, 7 + j)
        Next
        sMapX(i) = v(i + 1, 13): sMapY(i) = v(i + 1, 14)
        sSpr1(i) = v(i + 1, 15): sOff1(i) = v(i + 1, 16): sK1(i) = v(i + 1, 17): sYo1(i) = v(i + 1, 18)
        sSpr2(i) = v(i + 1, 19): sOff2(i) = v(i + 1, 20): sK2(i) = v(i + 1, 21): sYo2(i) = v(i + 1, 22)
        sOver(i) = v(i + 1, 23)
    Next
    v = ds.Range(ds.Cells(11, 24), ds.Cells(10 + NSEG, 24)).Value
    For i = 0 To NSEG - 1
        sOverK(i) = v(i + 1, 1)
    Next
    ' sprites: one row each from row 11, columns AA to AI
    ReDim spW(0 To NSPR - 1): ReDim spH(0 To NSPR - 1): ReDim spAX(0 To NSPR - 1): ReDim spAY(0 To NSPR - 1)
    ReDim spMode(0 To NSPR - 1): ReDim spO(0 To NSPR - 1)
    ReDim spEX1(0 To NSPR - 1): ReDim spEY1(0 To NSPR - 1): ReDim spEX2(0 To NSPR - 1): ReDim spEY2(0 To NSPR - 1)
    v = ds.Range(ds.Cells(11, 27), ds.Cells(10 + NSPR, 36)).Value
    n = 0
    For i = 0 To NSPR - 1
        spW(i) = v(i + 1, 1): spH(i) = v(i + 1, 2): spAX(i) = v(i + 1, 3): spAY(i) = v(i + 1, 4)
        spMode(i) = v(i + 1, 5)
        spEX1(i) = v(i + 1, 6): spEY1(i) = v(i + 1, 7): spEX2(i) = v(i + 1, 8): spEY2(i) = v(i + 1, 9)
        spO(i) = n
        n = n + spW(i) * spH(i)
    Next
    ReDim spPx(0 To n - 1)
    For i = 0 To NSPR - 1
        DecodePx CStr(v(i + 1, 10)), spW(i) * spH(i), spO(i), spPx
    Next
    ' sky: one row of the panorama per cell from row 11, column AK
    ReDim skyPx(0 To SKYW * GH - 1)
    v = ds.Range(ds.Cells(11, 37), ds.Cells(10 + GH, 37)).Value
    For i = 0 To GH - 1
        DecodePx CStr(v(i + 1, 1)), SKYW, i * SKYW, skyPx
    Next
    ' buffers
    ReDim buf(0 To NPIX - 1): ReDim curIdx(0 To NPIX - 1): ReDim rowDirty(0 To GH - 1)
    ReDim nI(0 To DRAWN - 1): ReDim nZ(0 To DRAWN - 1): ReDim nClip(0 To DRAWN - 1)
    ReDim p1s(0 To DRAWN - 1): ReDim p1x(0 To DRAWN - 1): ReDim p1y(0 To DRAWN - 1): ReDim p1w(0 To DRAWN - 1)
    ReDim p2s(0 To DRAWN - 1): ReDim p2x(0 To DRAWN - 1): ReDim p2y(0 To DRAWN - 1): ReDim p2w(0 To DRAWN - 1)
    rNm(0) = "You": rNm(1) = "Pivot": rNm(2) = "Macro": rNm(3) = "Vlook": rNm(4) = "Sumi": rNm(5) = "Hex"
    rCol(0) = C_K0: rCol(1) = C_K1: rCol(2) = C_K2: rCol(3) = C_K3: rCol(4) = C_K4: rCol(5) = C_K5
    For i = 0 To 5
        rOver(i) = -1
    Next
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
    gMsgT = 5
    If gAuto Then Exit Sub
    On Error Resume Next
    Application.StatusBar = "Cell Kart: " & s
End Sub

Private Sub BigMsg(ByVal id As Long, ByVal t As Double)
    msgBig = id
    msgBigT = t
End Sub

Private Sub SmallMsg(ByVal id As Long, ByVal t As Double)
    msgSmall = id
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
    wsRace.Range(wsRace.Cells(1, 1), wsRace.Cells(TROW + 10, COL0 + GW)).Select
    ActiveWindow.Zoom = True
    z = ActiveWindow.Zoom
    If z > 100 Then ActiveWindow.Zoom = 100
    ActiveWindow.ScrollRow = 1
    ActiveWindow.ScrollColumn = 1
    wsRace.Cells(BTNROW, COL0 + BC_START).Select
End Sub

' =====================================================================
'  Race logic
' =====================================================================

Private Sub NewRace(ByVal go As Boolean)
    Dim sk(0 To 4) As Double, i As Long, j As Long, t As Double, slots As Variant, k As Long, r As Long
    sk(0) = 0.975: sk(1) = 0.96: sk(2) = 0.945: sk(3) = 0.93: sk(4) = 0.91
    For i = 4 To 1 Step -1
        j = Int(Rnd * (i + 1))
        t = sk(i): sk(i) = sk(j): sk(j) = t
    Next
    For i = 0 To 5
        rDist(i) = 0: rX(i) = 0: rSpd(i) = 0: rLane(i) = (Rnd - 0.5) * 0.5
        If i = 0 Then rSkill(i) = 1 Else rSkill(i) = sk(i - 1)
        rItem(i) = 0: rItemT(i) = 0: rSpin(i) = 0: rHitL(i) = 0: rBoost(i) = 0: rFall(i) = 0
        rFin(i) = False: rFt(i) = 0: rSteer(i) = 0
    Next
    slots = Array(1, 2, 3, 4, 5, 0)
    For k = 0 To 5
        r = slots(k)
        rDist(r) = -((k \ 2) + 1) * 520 - 80
        If (k And 1) = 1 Then rX(r) = 0.36 Else rX(r) = -0.36
        rPrev(r) = rDist(r)
    Next
    pFall = 0: pFall0 = 0: pSteerV = 0: pScrape = 0: rCoins = 0
    For k = 0 To 2
        skOn(k) = False: skRes(k) = "": skHit(k) = 0
    Next
    hN = 0: raceT = 0: doneT = 0: histT = 0: bgOff = 0
    gLaps = ReadLaps()
    For i = 0 To 4
        gCheat(i) = 0
    Next
    If rOver(0) > KMH Then gCheat(0) = 1
    For i = 1 To 5
        If rOver(i) >= 0 Then gCheat(4) = gCheat(4) + 1
    Next
    For i = 0 To NBOX - 1
        bOn(i) = True: bT(i) = 0
    Next
    For i = 0 To NCOIN - 1
        cOn(i) = True: cT(i) = 0
    Next
    msgBig = -1: msgBigT = 0: msgSmall = -1: msgSmallT = 0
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
            If Abs(rX(r) - bX(b)) <= 0.3 Then
                If Crossed(r, bPos(b)) Then
                    bOn(b) = False
                    bT(b) = 2.2
                    If rItem(r) = 0 Then
                        If Rnd < 0.6 Then rItem(r) = 1 Else rItem(r) = 2
                        rItemT(r) = 1 + Rnd * 3.5
                        If r = 0 Then
                            If rItem(r) = 1 Then
                                Msg "Got a seeker. Press Space: it becomes a row in the table."
                            Else
                                Msg "Got a boost. Press Space."
                            End If
                        End If
                    End If
                End If
            End If
        End If
    Next
    If r <> 0 Then Exit Sub
    For b = 0 To NCOIN - 1
        If cOn(b) Then
            If Abs(rX(0) - cX(b)) <= 0.3 Then
                If Crossed(0, cPos(b)) Then
                    cOn(b) = False
                    cT(b) = 9
                    If rCoins < 10 Then rCoins = rCoins + 1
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
        rBoost(r) = 1.5
        rItem(r) = 0
        If r = 0 Then SmallMsg SP_W_BOOST, 1.3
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
    If FireSeeker(r, t) Then rItem(r) = 0 Else rItemT(r) = 1.5
End Sub

' Adds a seeker row to the race table. src is the racer firing it.
Private Function FireSeeker(ByVal src As Long, ByVal t As Long) As Boolean
    Dim k As Long, slot As Long
    slot = -1
    For k = 0 To 2
        If Not skOn(k) Then
            slot = k
            Exit For
        End If
    Next
    If slot < 0 Then
        If src = 0 Then Msg "The table only has room for 3 seeker rows. Wait for one to land."
        Exit Function
    End If
    skOn(slot) = True: skTgt(slot) = t: skHit(slot) = 0: skRes(slot) = ""
    skFrom(slot) = rNm(src)
    skDist(slot) = rDist(src) + 260
    skX(slot) = rX(src)
    WriteTarget slot
    If t = 0 And src > 0 Then
        Msg skFrom(slot) & " fired a seeker at you. It's a row in the table: change its target!"
    ElseIf src = 0 Then
        Msg "Seeker fired at " & rNm(t) & ". It's a row in the table now; change its target if you like."
    End If
    FireSeeker = True
End Function

Private Function HitRacer(ByVal t As Long) As Boolean
    If rFin(t) Then Exit Function
    If t = 0 And pFall > 0 Then Exit Function
    If rFall(t) > 0 Then Exit Function
    rSpin(t) = 1.4
    rHitL(t) = 1.8
    rSpd(t) = rSpd(t) * 0.25
    If t = 0 Then
        BigMsg SP_W__REF_, 1.2
        rCoins = MaxD(0, rCoins - 3)
    End If
    HitRacer = True
End Function

Private Sub StartFall()
    pFall = 0.0001
    pFall0 = raceT
    pFallX = rX(0)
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
    SmallMsg SP_W_UNDO, 1.4
    Msg "Undo: Drive. Rewound you 2 seconds."
End Sub

Private Sub FireItem()
    If gState <> 2 Then
        Msg "Items work once the race is on."
        Exit Sub
    End If
    If pFall > 0 Or rFin(0) Then Exit Sub
    If rItem(0) = 0 Then
        Msg "No item. Drive through a glowing item cell first."
        Exit Sub
    End If
    UseItem 0
End Sub

' Top speed: a typed speed cell wins; otherwise the racer's own pace.
Private Function TopSpeed(ByVal r As Long, ByVal pace As Double) As Double
    Dim t As Double
    If rOver(r) >= 0 Then
        t = BASESPD * (rOver(r) / KMH) ^ 0.6
    Else
        t = pace
    End If
    If rBoost(r) > 0 Then t = t * 1.35
    TopSpeed = t
End Function

' Keeps a racer between the rails, or starts a fall where there is no rail.
Private Function Edges(ByVal r As Long, ByVal i As Long) As Boolean
    If rX(r) < -LANEMAX Then
        If sRailL(i) Then
            rX(r) = -LANEMAX
            Edges = True
        ElseIf rX(r) < -FALLX Then
            Edges = True
        End If
    ElseIf rX(r) > LANEMAX Then
        If sRailR(i) Then
            rX(r) = LANEMAX
            Edges = True
        ElseIf rX(r) > FALLX Then
            Edges = True
        End If
    End If
End Function

Private Function OffEdge(ByVal r As Long, ByVal i As Long) As Boolean
    OffEdge = (rX(r) < -FALLX And Not sRailL(i)) Or (rX(r) > FALLX And Not sRailR(i))
End Function

Private Sub UpdatePlayer(ByVal dt As Double)
    Dim i As Long, maxS As Double, sp As Double, steer As Double, gas As Boolean, r As Long, d As Double
    i = SegIdx(rDist(0))
    pScrape = MaxD(0, pScrape - dt)
    If pFall > 0 Then
        pFall = pFall + dt
        If pFall > 2.6 Then
            pFall = 0: rX(0) = 0: rSpd(0) = 0
            Msg "Respawned. Ctrl+Z would have been quicker."
        End If
        Exit Sub
    End If
    maxS = TopSpeed(0, BASESPD * (1 + rCoins * 0.012))
    sp = rSpd(0) / BASESPD
    If rFin(0) Then
        rX(0) = rX(0) + Clamp(-rX(0), -dt, dt)
        rSpd(0) = rSpd(0) + Clamp(BASESPD * 0.6 - rSpd(0), -BASESPD * dt, BASESPD * 0.3 * dt)
        rSteer(0) = 0
    ElseIf rSpin(0) > 0 Then
        rSpin(0) = rSpin(0) - dt
        rSpd(0) = MaxD(0, rSpd(0) - BASESPD * 1.4 * dt)
    Else
        steer = dt * 1.35 * Clamp(sp, 0.35, 2.6)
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
            If rSpd(0) < maxS Then rSpd(0) = MinD(maxS, rSpd(0) + BASESPD * 0.45 * MaxD(1, maxS / BASESPD) * dt)
        ElseIf kDown Then
            rSpd(0) = rSpd(0) - BASESPD * 1.5 * dt
        Else
            rSpd(0) = rSpd(0) - BASESPD * 0.22 * dt
        End If
    End If
    pSteerV = pSteerV + Clamp(rSteer(0) * 2 - pSteerV, -8 * dt, 8 * dt)
    rX(0) = rX(0) - dt * sp * sCurve(i) * 0.24
    If rSpd(0) > maxS Then rSpd(0) = MaxD(maxS, rSpd(0) - BASESPD * 1.4 * dt)
    rSpd(0) = MaxD(0, rSpd(0))
    rBoost(0) = MaxD(0, rBoost(0) - dt)
    If Edges(0, i) Then
        If OffEdge(0, i) And Not rFin(0) Then
            StartFall
            Exit Sub
        End If
        If Abs(rX(0)) >= LANEMAX - 0.001 And rSpd(0) > BASESPD * 0.3 Then
            pScrape = 0.15
            rSpd(0) = rSpd(0) - BASESPD * 0.35 * dt
        End If
    End If
    rPrev(0) = rDist(0)
    rDist(0) = rDist(0) + rSpd(0) * dt
    For r = 1 To 5
        If rFall(r) <= 0 Then
            d = PMod(rDist(r) - rDist(0) + TL / 2, TL) - TL / 2
            If d > 0 And d < 300 And Abs(rX(r) - rX(0)) < 0.7 And rSpd(0) > rSpd(r) Then
                If rSpd(0) > rSpd(r) * 1.6 And rSpd(0) > BASESPD * 1.4 Then
                    ' far too fast to be stopped: knock them aside and keep going
                    If rSpin(r) <= 0 Then rSpin(r) = 0.7
                    If rX(r) >= rX(0) Then
                        rX(r) = MinD(LANEMAX, rX(r) + 0.35)
                    Else
                        rX(r) = MaxD(-LANEMAX, rX(r) - 0.35)
                    End If
                    rSpd(0) = rSpd(0) * 0.97
                    pScrape = 0.15
                Else
                    rSpd(0) = rSpd(r) * 0.92
                    If rX(0) >= rX(r) Then rX(0) = rX(0) + 0.06 Else rX(0) = rX(0) - 0.06
                End If
            End If
        End If
    Next
End Sub

Private Sub UpdateAI(ByVal r As Long, ByVal dt As Double)
    Dim ah As Long, gap As Double, rub As Double, tgt As Double, tx As Double, o As Long, d As Double
    Dim i As Long, push As Double, auth As Double, mv As Double, sp As Double
    If rFall(r) > 0 Then
        rFall(r) = rFall(r) - dt
        If rFall(r) <= 0 Then
            rX(r) = 0
            rSpd(r) = BASESPD * 0.3
        End If
        rPrev(r) = rDist(r)
        Exit Sub
    End If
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
    i = SegIdx(rDist(r))
    ah = SegIdx(rDist(r) + SEGL * 14)
    gap = rDist(r) - rDist(0)
    If rFin(0) Then rub = 1 Else rub = Clamp(1 - gap / 45000, 0.9, 1.03)
    tgt = BASESPD * rSkill(r) * rub * (1 - Abs(sCurve(ah)) * 0.012)
    If rFin(r) Then tgt = BASESPD * 0.6
    tgt = TopSpeed(r, tgt)
    rSpd(r) = rSpd(r) + Clamp(tgt - rSpd(r), -BASESPD * 1.2 * dt, BASESPD * 0.4 * MaxD(1, tgt / BASESPD) * dt)
    tx = Clamp(-sCurve(ah) * 0.07, -0.42, 0.42) + rLane(r)
    For o = 0 To 5
        If o <> r Then
            d = PMod(rDist(o) - rDist(r) + TL / 2, TL) - TL / 2
            If d > 0 And d < 1000 And Abs(rX(o) - rX(r)) < 0.6 Then
                If rX(o) > rX(r) Then tx = rX(o) - 0.75 Else tx = rX(o) + 0.75
                If d < 320 And rSpd(o) < rSpd(r) Then rSpd(r) = MaxD(rSpd(o), rSpd(r) - BASESPD * 0.6 * dt)
            End If
        End If
    Next
    tx = Clamp(tx, -0.55, 0.55)
    sp = rSpd(r) / BASESPD
    push = dt * sp * sCurve(i) * 0.24
    auth = dt * 1.35 * Clamp(sp, 0.35, 2.6)
    mv = Clamp(tx - rX(r) + push, -auth, auth)
    If Abs(tx - rX(r)) > 0.05 Then rSteer(r) = Sgn(tx - rX(r)) Else rSteer(r) = 0
    rX(r) = rX(r) + mv - push
    If Edges(r, i) Then
        If OffEdge(r, i) And Not rFin(r) Then
            rFall(r) = 1.6
            rSpd(r) = 0
        End If
    End If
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
            BigMsg SP_W_GO_, 0.9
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
        If Not (r = 0 And pFall > 0) And Not (gFrozen And r > 0) And rFall(r) <= 0 Then Pickup r
        rHitL(r) = MaxD(0, rHitL(r) - dt)
        If Not rFin(r) And rDist(r) >= gLaps * TL Then
            rFin(r) = True
            rFt(r) = raceT
            rItem(r) = 0
            If r = 0 Then
                gState = 3
                doneT = 0
                If gPlace(0) = 0 Or gRank(0) = 0 Then
                    BigMsg SP_W_YOU_WIN_, 3.2
                Else
                    BigMsg SP_W_FINISH_, 3.2
                End If
                Msg "Finished! Results in a moment."
            End If
        End If
    Next
    lapNow = Int(rDist(0) / TL)
    If lapNow > lapBefore And Not rFin(0) And lapNow > 0 Then
        If lapNow = gLaps - 1 Then
            BigMsg SP_W_FINAL_LAP, 2
        Else
            BigMsg SP_W_LAP, 1.6
        End If
    End If
    For b = 0 To NBOX - 1
        If Not bOn(b) Then
            bT(b) = bT(b) - dt
            If bT(b) <= 0 Then bOn(b) = True
        End If
    Next
    For b = 0 To NCOIN - 1
        If Not cOn(b) Then
            cT(b) = cT(b) - dt
            If cT(b) <= 0 Then cOn(b) = True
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
                    skRes(k) = "fizzled"
                Else
                    gap = rDist(t) - skDist(k)
                    If Abs(gap) <= SEEKSPD * dt + 160 Then
                        skHit(k) = 1.4
                        If HitRacer(t) Then
                            skRes(k) = "hit " & rNm(t) & "!"
                            If t = 0 Then Msg skFrom(k) & "'s seeker hit you. Should have changed its target."
                        Else
                            skRes(k) = "missed"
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
    bgOff = bgOff + sCurve(SegIdx(rDist(0))) * (rSpd(0) / BASESPD) * dt * 9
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

' Adds colour c to one pixel (for glows).
Private Sub AddC(ByVal o As Long, ByVal c As Long)
    Dim a As Long, r As Long, g As Long, b As Long
    a = buf(o)
    r = (a And 255) + (c And 255): If r > 255 Then r = 255
    g = ((a \ 256) And 255) + ((c \ 256) And 255): If g > 255 Then g = 255
    b = ((a \ 65536) And 255) + ((c \ 65536) And 255): If b > 255 Then b = 255
    buf(o) = r + g * 256& + b * 65536
End Sub

' Darkens a soft ellipse (a shadow).
Private Sub Shade(ByVal cx As Double, ByVal cy As Double, ByVal rx As Double, ByVal ry As Double, ByVal k As Double, ByVal clip As Long)
    Dim x As Long, y As Long, dx As Double, dy As Double, q As Double, o As Long
    If rx < 0.5 Or ry < 0.5 Then Exit Sub
    For y = Int(cy - ry) To Int(cy + ry)
        If y >= 0 And y < GH And y < clip Then
            o = y * GW
            For x = Int(cx - rx) To Int(cx + rx)
                If x >= 0 And x < GW Then
                    dx = (x + 0.5 - cx) / rx: dy = (y + 0.5 - cy) / ry
                    q = dx * dx + dy * dy
                    If q < 1 Then buf(o + x) = Mix(buf(o + x), C_BLACK, k * (1 - q * 0.6))
                End If
            Next
        End If
    Next
End Sub

' Draws sprite id with its anchor at (px, py), scaled by sc. flip mirrors it.
' Opaque sprites replace pixels (optionally tinted); glow sprites add to them.
Private Sub BlitS(ByVal id As Long, ByVal px As Double, ByVal py As Double, ByVal sc As Double, ByVal clip As Long, _
                  ByVal tint As Long, ByVal tk As Double, ByVal flip As Boolean)
    Dim sw As Long, sh As Long, x As Double, y As Double, w As Double, h As Double
    Dim x0 As Long, x1 As Long, y0 As Long, y1 As Long, kx As Double, yy As Long, xx As Long
    Dim rowO As Long, sx As Long, sy As Long, c As Long, o As Long, md As Long
    If sc <= 0 Then Exit Sub
    sw = spW(id): sh = spH(id)
    w = sw * sc: h = sh * sc
    If w < 0.6 Or h < 0.6 Then Exit Sub
    If flip Then x = px - (sw - spAX(id)) * sc Else x = px - spAX(id) * sc
    y = py - spAY(id) * sc
    x0 = -Int(-(x - 0.5)): If x0 < 0 Then x0 = 0
    x1 = -Int(-(x + w - 0.5)): If x1 > GW Then x1 = GW
    y0 = -Int(-(y - 0.5)): If y0 < 0 Then y0 = 0
    y1 = -Int(-(y + h - 0.5))
    If y1 > clip Then y1 = clip
    If y1 > GH Then y1 = GH
    kx = 1 / sc
    md = spMode(id)
    For yy = y0 To y1 - 1
        sy = Int((yy + 0.5 - y) * kx)
        If sy > sh - 1 Then sy = sh - 1
        If sy < 0 Then sy = 0
        rowO = spO(id) + sy * sw
        o = yy * GW
        For xx = x0 To x1 - 1
            sx = Int((xx + 0.5 - x) * kx)
            If sx > sw - 1 Then sx = sw - 1
            If sx < 0 Then sx = 0
            If flip Then sx = sw - 1 - sx
            c = spPx(rowO + sx)
            If c >= 0 Then
                If md = 1 Then
                    AddC o + xx, c
                ElseIf tint >= 0 Then
                    buf(o + xx) = Mix(c, tint, tk)
                Else
                    buf(o + xx) = c
                End If
            End If
        Next
    Next
End Sub

' HUD sprites: unscaled, top-left at (x, y).
Private Sub Spr(ByVal id As Long, ByVal x As Double, ByVal y As Double)
    BlitS id, RoundH(x) + spAX(id), RoundH(y) + spAY(id), 1, GH, -1, 0, False
End Sub

Private Function GlyphId(ByVal ch As String, ByVal gbase As Long) As Long
    GlyphId = -1
    If ch >= "0" And ch <= "9" Then
        GlyphId = gbase + Asc(ch) - 48
    ElseIf ch = "/" Then
        GlyphId = gbase + 10
    ElseIf gbase = SP_D Then
        If ch = ":" Then
            GlyphId = gbase + 11
        ElseIf ch = "." Then
            GlyphId = gbase + 12
        ElseIf ch = "x" Then
            GlyphId = gbase + 13
        End If
    End If
End Function

Private Function TextW(ByVal s As String, ByVal gbase As Long) As Long
    Dim i As Long, id As Long, w As Long
    For i = 1 To Len(s)
        id = GlyphId(Mid$(s, i, 1), gbase)
        If id >= 0 Then w = w + spW(id) - 1
    Next
    TextW = w + 1
End Function

Private Sub DrawText(ByVal s As String, ByVal x As Double, ByVal y As Double, ByVal gbase As Long)
    Dim i As Long, id As Long, xi As Long
    xi = RoundH(x)
    For i = 1 To Len(s)
        id = GlyphId(Mid$(s, i, 1), gbase)
        If id >= 0 Then
            Spr id, xi, y
            xi = xi + spW(id) - 1
        End If
    Next
End Sub

Private Sub DrawSky()
    Dim x As Long, y As Long, o As Long, so As Long, sx As Long, ofs As Long
    ofs = Int(PMod(bgOff, SKYW))
    For y = 0 To GH - 1
        o = y * GW
        so = y * SKYW
        sx = ofs
        For x = 0 To GW - 1
            buf(o + x) = skyPx(so + sx)
            sx = sx + 1
            If sx >= SKYW Then sx = 0
        Next
    Next
End Sub

Private Sub Render()
    Dim camPos As Double, bi As Long, bpct As Double, psI As Long, ppct As Double, pY As Double
    Dim clip As Long, xx As Double, dx As Double, camX As Double, camY As Double, n As Long, i As Long, cz As Double
    Dim z1 As Double, s1 As Double, s2 As Double, fog As Double, k As Long, y As Long, x As Long, o As Long
    Dim y0 As Long, y1 As Long, t As Double, cx As Double, w As Double, rr As Double, cw As Double, lw As Double
    Dim lineC As Long, edgeC As Long, hseg As Double, a As Double, px As Long, fl As Long
    camPos = PMod(rDist(0) - PZ, TL)
    bi = Int(camPos / SEGL)
    If bi >= NSEG Then bi = NSEG - 1
    bpct = (camPos - bi * SEGL) / SEGL
    psI = SegIdx(rDist(0))
    ppct = (PMod(rDist(0), TL) - psI * SEGL) / SEGL
    pY = sY1(psI) + (sY2(psI) - sY1(psI)) * ppct
    DrawSky
    ' road, front to back with clipping
    clip = GH: xx = 0: dx = -(sCurve(bi) * bpct)
    camX = rX(0) * ROADW: camY = pY + CAMH
    For n = 0 To DRAWN - 1
        i = (bi + n) Mod NSEG
        If bi + n >= NSEG Then cz = camPos - TL Else cz = camPos
        nI(n) = i
        nClip(n) = clip
        z1 = i * SEGL - cz
        nZ(n) = z1
        If z1 > 20 Then
            s1 = FOC / z1: s2 = FOC / (z1 + SEGL)
            p1s(n) = s1
            p1x(n) = GW / 2 - s1 * (camX - xx)
            p1y(n) = HORY - s1 * (sY1(i) - camY)
            p1w(n) = s1 * ROADW
            p2s(n) = s2
            p2x(n) = GW / 2 - s2 * (camX - xx - dx)
            p2y(n) = HORY - s2 * (sY2(i) - camY)
            p2w(n) = s2 * ROADW
        End If
        xx = xx + dx
        dx = dx + sCurve(i)
        If z1 > 20 Then
            If p2y(n) < p1y(n) And p2y(n) < clip Then
                fog = (n / DRAWN) ^ 1.7
                If fog > 0.8 Then fog = 0.8
                fl = sFlag(i)
                For k = 0 To 5
                    cc(k) = Mix(sCol(i * 6 + k), C_HAZE, fog)
                Next
                If fl = 2 Then
                    If ((i + Int(gTime * 14)) Mod 3) = 0 Then
                        cc(2) = Mix(C_PADA, C_HAZE, fog)
                    Else
                        cc(2) = Mix(C_PADB, C_HAZE, fog)
                    End If
                    cc(3) = cc(2)
                End If
                lineC = Mix(C_GRID, C_HAZE, fog)
                edgeC = Mix(C_EDGE, C_HAZE, fog * 0.8)
                y0 = -Int(-(p2y(n) - 0.5)): If y0 < 0 Then y0 = 0
                y1 = -Int(-(p1y(n) - 0.5)): If y1 > clip Then y1 = clip
                hseg = p1y(n) - p2y(n)
                For y = y0 To y1 - 1
                    t = (y + 0.5 - p2y(n)) / hseg
                    cx = p2x(n) + (p1x(n) - p2x(n)) * t
                    w = p2w(n) + (p1w(n) - p2w(n)) * t
                    rr = w * 0.045: If rr < 0.6 Then rr = 0.6
                    SpanRow y, cx - w - rr, cx - w, edgeC
                    SpanRow y, cx + w, cx + w + rr, edgeC
                    If fl = 1 Then
                        x = -Int(-(cx - w - 0.5)): If x < 0 Then x = 0
                        px = -Int(-(cx + w - 0.5)): If px > GW Then px = GW
                        o = y * GW
                        Do While x < px
                            If ((Int((x + 0.5 - (cx - w)) / (2 * w) * 10) + Int(t * 2) + i) And 1) = 1 Then
                                buf(o + x) = Mix(C_WHITE, C_HAZE, fog)
                            Else
                                buf(o + x) = Mix(C_CHK, C_HAZE, fog)
                            End If
                            x = x + 1
                        Loop
                    ElseIf t > 0.93 And hseg > 4 Then
                        SpanRow y, cx - w, cx + w, lineC
                    Else
                        cw = w / 3
                        lw = cw * 0.06: If lw < 0.3 Then lw = 0.3
                        SpanRow y, cx - w, cx + w, lineC
                        For k = 0 To 5
                            a = cx - w + k * cw
                            SpanRow y, a + lw, a + cw - lw, cc(k)
                        Next
                    End If
                Next
                If y0 < clip Then clip = y0
            End If
        End If
    Next
    DrawEntities bi
    DrawPlayer psI
    Hud
End Sub

' A guard rail along one edge of segment n: a bright bar with a glow under it.
Private Sub DrawRail(ByVal n As Long, ByVal side As Long)
    Dim xa As Double, xb As Double, ya As Double, yb As Double, sa As Double, sb As Double, clip As Long
    Dim x As Long, x0 As Long, x1 As Long, t As Double, s As Double, yg As Double, top As Double, th As Double
    Dim y As Long, o As Long, fog As Double, rc As Long, gc As Long, pc As Long, pw As Double
    Dim y0 As Long, y1 As Long, xs As Long
    xa = p1x(n) + side * p1w(n) * 1.06: ya = p1y(n): sa = p1s(n)
    xb = p2x(n) + side * p2w(n) * 1.06: yb = p2y(n): sb = p2s(n)
    clip = nClip(n)
    fog = (n / DRAWN) ^ 1.7: If fog > 0.8 Then fog = 0.8
    rc = Mix(C_RAIL, C_HAZE, fog)
    gc = Mix(C_RAILGLOW, C_BLACK, fog)
    pc = Mix(C_POST, C_HAZE, fog)
    x0 = Int(MinD(xa, xb)): x1 = Int(MaxD(xa, xb))
    If x0 < 0 Then x0 = 0
    If x1 > GW - 1 Then x1 = GW - 1
    For x = x0 To x1
        If Abs(xb - xa) < 0.001 Then t = 0 Else t = Clamp((x + 0.5 - xa) / (xb - xa), 0, 1)
        s = sa + (sb - sa) * t
        yg = ya + (yb - ya) * t
        top = yg - RAILH * s
        th = RAILT * s: If th < 1 Then th = 1
        y0 = Int(top): If y0 < 0 Then y0 = 0
        y1 = Int(top + th): If y1 > clip Then y1 = clip
        If y1 > GH Then y1 = GH
        For y = y0 To y1 - 1
            buf(y * GW + x) = rc
        Next
        y0 = Int(top + th): If y0 < 0 Then y0 = 0
        y1 = Int(yg): If y1 > clip Then y1 = clip
        If y1 > GH Then y1 = GH
        For y = y0 To y1 - 1
            AddC y * GW + x, gc
        Next
    Next
    If (nI(n) Mod 2) = 0 Then
        pw = 46 * sa: If pw < 1 Then pw = 1
        top = ya - RAILH * sa
        xs = Int(xa - pw / 2)
        For x = xs To Int(xs + pw - 0.01)
            If x >= 0 And x < GW Then
                y0 = Int(top): If y0 < 0 Then y0 = 0
                y1 = Int(ya): If y1 > clip Then y1 = clip
                If y1 > GH Then y1 = GH
                For y = y0 To y1 - 1
                    buf(y * GW + x) = pc
                Next
            End If
        Next
    End If
End Sub

Private Sub AddEnt(ByVal kind As Long, ByVal idx As Long, ByVal z As Double, ByVal x As Double, ByVal bi As Long)
    Dim si As Long, n As Long
    If nEnt > 63 Then Exit Sub
    si = Int(z / SEGL)
    If si >= NSEG Then si = NSEG - 1
    n = (si - bi + NSEG) Mod NSEG
    If n >= DRAWN Then Exit Sub
    entN(nEnt) = n: entK(nEnt) = kind: entI(nEnt) = idx: entZ(nEnt) = z: entX(nEnt) = x
    nEnt = nEnt + 1
End Sub

' Picks the kart pose and mip level for racer r at screen scale sc.
Private Sub KartPose(ByVal r As Long, ByVal ex As Double, ByVal sc As Double, id As Long, flip As Boolean, msc As Double)
    Dim v As Long, mip As Long, ph As Long
    flip = False
    If rSpin(r) > 0 Or rFall(r) > 0 Then
        ph = Int(gTime * 12) Mod 4
        If ph = 0 Then
            v = 0
        ElseIf ph = 1 Then
            v = 2
        ElseIf ph = 2 Then
            v = 3
        Else
            v = 2
            flip = True
        End If
    ElseIf rSteer(r) < 0 Or ex < GW * 0.22 Then
        v = 1
    ElseIf rSteer(r) > 0 Or ex > GW * 0.78 Then
        v = 1
        flip = True
    Else
        v = 0
    End If
    msc = sc * AIK
    If msc >= 0.72 Then
        mip = 0
    ElseIf msc >= 0.36 Then
        mip = 1
        msc = msc * 2
    Else
        mip = 2
        msc = msc * 4
    End If
    id = SP_KART + (r - 1) * 12 + v * 3 + mip
End Sub

Private Sub DrawEntities(ByVal bi As Long)
    Dim r As Long, b As Long, k As Long, n As Long, e As Long, i As Long, id As Long, flip As Boolean
    Dim sc As Double, pct As Double, ex As Double, ey As Double, msc As Double, bob As Double, mip As Long
    Dim fz As Boolean, clip As Long, sx As Double, fall As Double
    nEnt = 0
    For r = 1 To 5
        AddEnt 0, r, PMod(rDist(r), TL), rX(r), bi
    Next
    For b = 0 To NBOX - 1
        If bOn(b) Then AddEnt 1, b, bPos(b), bX(b), bi
    Next
    For b = 0 To NCOIN - 1
        If cOn(b) Then AddEnt 3, b, cPos(b), cX(b), bi
    Next
    For k = 0 To 2
        If skOn(k) And skRes(k) = "" Then AddEnt 2, k, PMod(skDist(k), TL), skX(k), bi
    Next
    For n = DRAWN - 1 To 0 Step -1
        If nZ(n) > 20 Then
            i = nI(n)
            clip = nClip(n)
            If sRailL(i) Then DrawRail n, -1
            If sRailR(i) Then DrawRail n, 1
            sc = p1s(n)
            If sSpr1(i) >= 0 Then
                BlitS sSpr1(i), p1x(n) + sc * sOff1(i) * ROADW, p1y(n) - sc * sYo1(i), sc * sK1(i), clip, -1, 0, False
            End If
            If sSpr2(i) >= 0 Then
                BlitS sSpr2(i), p1x(n) + sc * sOff2(i) * ROADW, p1y(n) - sc * sYo2(i), sc * sK2(i), clip, -1, 0, False
            End If
            If sOver(i) >= 0 Then BlitS sOver(i), p1x(n), p1y(n), sc * sOverK(i), clip, -1, 0, False
            For e = 0 To nEnt - 1
                If entN(e) = n Then
                    pct = (entZ(e) - i * SEGL) / SEGL
                    sc = p1s(n) + (p2s(n) - p1s(n)) * pct
                    ex = p1x(n) + (p2x(n) - p1x(n)) * pct + sc * entX(e) * ROADW
                    ey = p1y(n) + (p2y(n) - p1y(n)) * pct
                    If entK(e) = 0 Then
                        r = entI(e)
                        fall = 0
                        If rFall(r) > 0 Then fall = (1.6 - rFall(r)) ^ 2 * 2600
                        KartPose r, ex, sc, id, flip, msc
                        If fall = 0 Then Shade ex, ey - 0.4 * sc * 100, 330 * sc, 70 * sc, 0.45, clip
                        fz = gFrozen And Not rFin(r)
                        If fz Then
                            BlitS id, ex, ey + fall * sc, msc, clip, C_ICE, 0.55, flip
                            BlitS SP_FROST, ex, ey, sc * 26, clip, -1, 0, False
                        Else
                            BlitS id, ex, ey + fall * sc, msc, clip, -1, 0, flip
                        End If
                        If rHitL(r) > 0 And sc * AIK > 0.3 Then
                            BlitS SP_SPARK, ex - 60 * sc, ey - 500 * sc, sc * 40, clip, -1, 0, False
                            BlitS SP_SPARK, ex + 70 * sc, ey - 420 * sc, sc * 30, clip, -1, 0, False
                        End If
                    ElseIf entK(e) = 1 Then
                        bob = Sin(gTime * 3 + entX(e) * 5) * 40
                        BlitS SP_ITEMGLOW, ex, ey - (60 + bob) * sc, sc * 34, clip, -1, 0, False
                        If sc * ITK >= 0.6 Then
                            mip = 0
                            msc = sc * ITK
                        Else
                            mip = 1
                            msc = sc * ITK * 2
                        End If
                        BlitS SP_ITEM + (Int(gTime * 2.5 + entX(e) * 2) And 1) * 2 + mip, ex, ey - (90 + bob) * sc, msc, clip, -1, 0, False
                    ElseIf entK(e) = 3 Then
                        BlitS SP_COIN + (Int(gTime * 5 + entZ(e) / 300) And 1), ex, ey - 110 * sc, sc * COINK, clip, -1, 0, False
                    Else
                        BlitS SP_SEEKGLOW, ex, ey - 260 * sc, sc * 26, clip, -1, 0, False
                        BlitS SP_SEEKER, ex, ey - 280 * sc, sc * SEEKK, clip, -1, 0, False
                    End If
                End If
            Next
        End If
    Next
End Sub

Private Sub DrawPlayer(ByVal psI As Long)
    Dim id As Long, flip As Boolean, bump As Long, fy As Double, kx As Double, ky As Double, sv As Long, ph As Long
    Dim fl As Long, i As Long, sx As Long, sy As Long, sc As Double
    flip = False
    If pFall > 0 Or rSpin(0) > 0 Then
        ph = Int(gTime * 12) Mod 4
        If ph = 0 Then
            id = SP_PLAYER + 2
        ElseIf ph = 1 Then
            id = SP_PLAYER + 5
        ElseIf ph = 2 Then
            id = SP_PLAYER + 6
        Else
            id = SP_PLAYER + 5
            flip = True
        End If
    Else
        sv = RoundH(pSteerV)
        id = SP_PLAYER + 2 + sv
    End If
    bump = 0
    If pScrape > 0 Then bump = Int(gTime * 20) And 1
    kx = GW / 2: ky = GROUNDY + bump
    sc = 1
    If pFall > 0 Then
        fy = pFall * pFall * 26
        ky = ky + fy
        kx = kx + Sgn(pFallX) * pFall * 22
        sc = MaxD(0.25, 1 - pFall * 0.3)
    Else
        Shade kx, ky - 1, 26, 4, 0.55, GH
    End If
    If pFall <= 0 And rSpin(0) <= 0 And rSpd(0) > 200 Then
        If rBoost(0) > 0 Or rOver(0) > KMH * 2 Then
            fl = SP_BOOSTFX + (Int(gTime * 18) And 1)
        Else
            fl = SP_FLAME + (Int(gTime * 18) And 1)
        End If
        BlitS fl, kx + spEX1(id), ky + spEY1(id), 1, GH, -1, 0, False
        BlitS fl, kx + spEX2(id), ky + spEY2(id), 1, GH, -1, 0, False
    End If
    BlitS id, kx, ky, sc, GH, -1, 0, flip
    If pScrape > 0 Then
        If rX(0) < 0 Then sx = kx - 24 Else sx = kx + 24
        For i = 1 To 3
            BlitS SP_SPARK, sx + Int(Rnd * 7) - 3, ky - 4 - Int(Rnd * 8), 1, GH, -1, 0, False
        Next
    End If
    If rBoost(0) > 0 Or (rOver(0) > KMH * 2 And rSpd(0) > BASESPD * 1.4) Then
        For i = 1 To 6
            If Rnd < 0.5 Then sx = Int(Rnd * 30) Else sx = GW - 1 - Int(Rnd * 30)
            sy = 30 + Int(Rnd * 55)
            For fl = 0 To 3 + Int(Rnd * 4)
                If sy + fl < GH Then AddC (sy + fl) * GW + sx, C_SPEEDLINE
            Next
        Next
    End If
End Sub

Private Sub Hud()
    Dim pos As Long, s As String, k As Long, n As Long, id As Long, mx As Long, my As Long, r As Long, x As Long, y As Long
    Dim blink As Boolean, w As Long
    blink = (Int(gTime * 2) And 1) = 1
    If gState = 0 Then
        Spr SP_W_CELL_KART, (GW - spW(SP_W_CELL_KART)) / 2, 8
        If blink Or gAuto Then Spr SP_W_DOUBLE_CLICK_START, (GW - spW(SP_W_DOUBLE_CLICK_START)) / 2, 34
        Exit Sub
    End If
    ' item box, top left
    Spr SP_IFRAME, 3, 3
    If rItem(0) = 1 Then
        Spr SP_ISEEK, 3 + (spW(SP_IFRAME) - spW(SP_ISEEK)) / 2, 3 + (spH(SP_IFRAME) - spH(SP_ISEEK)) / 2
    ElseIf rItem(0) = 2 Then
        Spr SP_IBOOST, 3 + (spW(SP_IFRAME) - spW(SP_IBOOST)) / 2, 3 + (spH(SP_IFRAME) - spH(SP_IBOOST)) / 2
    End If
    ' track map, top right
    mx = GW - spW(SP_MAP) - 3: my = 3
    Spr SP_MAP, mx, my
    For k = 5 To 0 Step -1
        r = k
        n = SegIdx(rDist(r))
        x = mx + sMapX(n): y = my + sMapY(n)
        If r = 0 Then
            FillRect x - 2, y - 2, 5, 5, C_OUTLINE
            FillRect x - 1, y - 1, 3, 3, rCol(0)
        ElseIf rFall(r) <= 0 Then
            FillRect x - 1, y - 1, 3, 3, C_OUTLINE
            FillRect x, y, 1, 1, rCol(r)
            If gFrozen And Not rFin(r) Then FillRect x, y, 1, 1, C_ICE
        End If
    Next
    ' race clock under the map
    If rFin(0) Then s = FmtT(rFt(0)) Else s = FmtT(raceT)
    DrawText s, GW - 3 - TextW(s, SP_D), my + spH(SP_MAP) + 1, SP_D
    ' coins and lap, bottom left
    Spr SP_ICOIN, 3, 64
    DrawText Format(rCoins, "00"), 16, 64, SP_D
    Spr SP_IFLAG, 3, 76
    DrawText LapOf(0) & "/" & gLaps, 16, 74, SP_M
    ' place, bottom right
    pos = gPlace(0) + 1
    id = SP_PLACE + pos - 1
    Spr id, GW - spW(id) - 3, GH - spH(id) - 2
    ' warnings and messages
    For k = 0 To 2
        If skOn(k) And skRes(k) = "" And skTgt(k) = 0 Then
            If blink Then Spr SP_W_SEEKER_INCOMING, (GW - spW(SP_W_SEEKER_INCOMING)) / 2, 31
            Exit For
        End If
    Next
    If gState = 1 Then
        n = -Int(-cdT)
        If n >= 1 And n <= 3 Then
            If n = 1 Then
                id = SP_W_1
            ElseIf n = 2 Then
                id = SP_W_2
            Else
                id = SP_W_3
            End If
            Spr id, (GW - spW(id)) / 2, 12
        End If
    End If
    If pFall > 0 Then
        Spr SP_W__FALL_, (GW - spW(SP_W__FALL_)) / 2, 12
        If blink Then Spr SP_W_CTRL_Z_TO_UNDO, (GW - spW(SP_W_CTRL_Z_TO_UNDO)) / 2, 34
    ElseIf msgBigT > 0 And msgBig >= 0 Then
        If msgBig = SP_W_LAP Then
            s = CStr(LapOf(0))
            w = spW(SP_W_LAP) + 3 + TextW(s, SP_M)
            Spr SP_W_LAP, (GW - w) / 2, 14
            DrawText s, (GW - w) / 2 + spW(SP_W_LAP) + 3, 14, SP_M
        Else
            Spr msgBig, (GW - spW(msgBig)) / 2, 12
        End If
    ElseIf gFrozen And (Int(gTime * 1.5) And 1) = 1 Then
        Spr SP_W_PANES_FROZEN, (GW - spW(SP_W_PANES_FROZEN)) / 2, 14
    End If
    If msgSmallT > 0 And msgSmall >= 0 Then Spr msgSmall, (GW - spW(msgSmall)) / 2, 40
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

' Quantises the frame to the palette and writes the rows that changed,
' in as few rectangular blocks as possible.
Private Sub WriteFrame()
    Dim i As Long, c As Long, q As Long, idx As Long, y As Long, x As Long, y0 As Long, y1 As Long, fv() As Variant
    Dim o As Long
    For y = 0 To GH - 1
        rowDirty(y) = False
    Next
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
            rowDirty(i \ GW) = True
        End If
    Next
    On Error Resume Next
    y = 0
    Do While y < GH
        If rowDirty(y) Then
            y0 = y: y1 = y
            Do While y1 + 1 < GH
                If rowDirty(y1 + 1) Then
                    y1 = y1 + 1
                ElseIf y1 + 2 < GH Then
                    If rowDirty(y1 + 2) Then
                        y1 = y1 + 2
                    Else
                        Exit Do
                    End If
                Else
                    Exit Do
                End If
            Loop
            ReDim fv(1 To y1 - y0 + 1, 1 To GW)
            For y = y0 To y1
                o = y * GW
                For x = 0 To GW - 1
                    fv(y - y0 + 1, x + 1) = curIdx(o + x)
                Next
            Next
            wsRace.Range(wsRace.Cells(ROW0 + y0, COL0), wsRace.Cells(ROW0 + y1, COL0 + GW - 1)).Value = fv
            y = y1 + 1
        Else
            y = y + 1
        End If
    Loop
End Sub

' =====================================================================
'  The race table (under the track) and the button bar
' =====================================================================

Private Sub ClearShadow()
    Dim i As Long
    For i = 0 To 79
        tSh(i) = Chr$(1)
    Next
    For i = 0 To 2
        skRowOn(i) = -1
    Next
    gFlagShown = -1
    msgShown = Chr$(1)
End Sub

Private Function TCol(ByVal c As Long) As Long
    If c = 0 Then
        TCol = TC_POS
    ElseIf c = 1 Then
        TCol = TC_RACER
    ElseIf c = 2 Then
        TCol = TC_LAP
    ElseIf c = 3 Then
        TCol = TC_SPEED
    Else
        TCol = TC_ITEM
    End If
End Function

' Writes table cell (row k of the body, column c) when its text changed.
Private Sub SetT(ByVal k As Long, ByVal c As Long, ByVal v As Variant)
    Dim s As String
    s = CStr(v)
    If tSh(k * 5 + c) = s Then Exit Sub
    tSh(k * 5 + c) = s
    wsRace.Cells(TROW + 1 + k, TCol(c)).Value = v
End Sub

Private Function ItemText(ByVal r As Long) As String
    If rItem(r) = 1 Then
        ItemText = "seeker"
    ElseIf rItem(r) = 2 Then
        ItemText = "boost"
    Else
        ItemText = "-"
    End If
End Function

Private Function SpeedShown(ByVal r As Long) As Long
    If r > 0 And gFrozen And Not rFin(r) Then
        SpeedShown = 0
    ElseIf rOver(r) >= 0 Then
        SpeedShown = rOver(r)
    Else
        SpeedShown = CLng(rSpd(r) / BASESPD * KMH)
    End If
End Function

Private Sub WritePanel()
    Dim k As Long, r As Long, s As String, want As Integer, fl As Integer
    On Error Resume Next
    Application.EnableEvents = False
    ReadTable
    For k = 0 To 5
        r = gRank(k)
        rowRacer(k) = r
        SetT k, 0, k + 1
        SetT k, 1, rNm(r)
        If rFin(r) Then
            SetT k, 2, gLaps & "/" & gLaps
        Else
            SetT k, 2, LapOf(r) & "/" & gLaps
        End If
        SetT k, 3, SpeedShown(r)
        SetT k, 4, ItemText(r)
    Next
    For k = 0 To 2
        If skOn(k) Then
            If skRes(k) <> "" Then s = "seeker: " & skRes(k) Else s = "seeker (from " & skFrom(k) & ")"
            SetT 6 + k, 1, s
            SetT 6 + k, 2, "-"
            SetT 6 + k, 3, 999
            want = 1
        Else
            want = 0
        End If
        If want <> skRowOn(k) Then
            skRowOn(k) = want
            wsRace.Rows(TROW + 7 + k).Hidden = (want = 0)
        End If
    Next
    If gFrozen Then fl = 1 Else fl = 0
    If fl <> gFlagShown Then
        gFlagShown = fl
        wsRace.Cells(FLAGROW, FLAGCOL).Value = fl
    End If
    If gMsg <> msgShown Then
        msgShown = gMsg
        wsRace.Cells(BTNROW, COL0 + BC_MSG).Value = gMsg
    End If
    Application.EnableEvents = True
End Sub

Private Sub WriteTarget(ByVal k As Long)
    Dim s As String
    If skOn(k) Then s = rNm(skTgt(k)) Else s = ""
    skShown(k) = s
    On Error Resume Next
    Application.EnableEvents = False
    wsRace.Cells(TROW + 7 + k, TC_ITEM).Value = s
    Application.EnableEvents = True
End Sub

' Picks up anything you typed into the table: speed cells and seeker targets.
Private Sub ReadTable()
    Dim v As Variant, k As Long, s As String, r As Long
    On Error Resume Next
    v = wsRace.Range(wsRace.Cells(TROW + 1, TC_SPEED), wsRace.Cells(TROW + 6, TC_SPEED)).Value
    If Not IsEmpty(v) And Not IsError(v) Then
        For k = 0 To 5
            If tSh(k * 5 + 3) <> Chr$(1) Then
                s = ""
                If Not IsError(v(k + 1, 1)) Then s = CStr(v(k + 1, 1))
                If s <> tSh(k * 5 + 3) Then SpeedEdit k, v(k + 1, 1)
            End If
        Next
    End If
    v = wsRace.Range(wsRace.Cells(TROW + 7, TC_ITEM), wsRace.Cells(TROW + 9, TC_ITEM)).Value
    If IsEmpty(v) Or IsError(v) Then Exit Sub
    For k = 0 To 2
        s = ""
        If Not IsError(v(k + 1, 1)) Then s = Trim$(CStr(v(k + 1, 1)))
        If LCase$(Left$(s, 7)) = "target:" Then s = Trim$(Mid$(s, 8))
        If s <> skShown(k) Then
            r = FindRacer(s)
            If skOn(k) And skRes(k) = "" Then
                If r < 0 Then
                    Msg "#NAME? No racer called """ & Left$(s, 20) & """. Pick one from the list."
                ElseIf r <> skTgt(k) Then
                    skTgt(k) = r
                    gCheat(2) = gCheat(2) + 1
                    If r = 0 Then
                        Msg "That seeker now targets you. Bold choice."
                    Else
                        Msg "Seeker redirected at " & rNm(r) & "."
                    End If
                End If
            End If
            WriteTarget k
        End If
    Next
End Sub

' You typed into the speed cell of table row k.
Private Sub SpeedEdit(ByVal k As Long, ByVal v As Variant)
    Dim r As Long, n As Long
    r = rowRacer(k)
    If IsEmpty(v) Then
        rOver(r) = -1
        If r = 0 Then
            Msg "Speed cleared: back to normal."
        Else
            Msg rNm(r) & "'s speed is back to normal."
        End If
        tSh(k * 5 + 3) = Chr$(1)
        Exit Sub
    End If
    If Not IsNumeric(v) Then
        Msg "#VALUE! Speed needs a number, like 999."
        tSh(k * 5 + 3) = Chr$(1)
        Exit Sub
    End If
    n = Clamp(Int(CDbl(v) + 0.5), 0, 999)
    rOver(r) = n
    tSh(k * 5 + 3) = Chr$(1)
    If r = 0 Then
        If n > KMH Then gCheat(0) = gCheat(0) + 1
        If n >= 999 Then
            Msg "Speed is a cell. You typed 999."
            SmallMsg SP_W_SPEED_999, 1.6
        ElseIf n = 0 Then
            Msg "Your speed is 0. You will not be going anywhere."
        Else
            Msg "Your speed is now " & n & "."
        End If
    Else
        gCheat(4) = gCheat(4) + 1
        If n = 0 Then
            Msg rNm(r) & "'s speed is 0. Parked."
        Else
            Msg rNm(r) & "'s speed is now " & n & "."
        End If
    End If
End Sub

Private Function FindRacer(ByVal s As String) As Long
    Dim i As Long, q As String
    FindRacer = -1
    q = LCase$(Trim$(s))
    If Left$(q, 8) = "target: " Then q = Mid$(q, 9)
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
    v = wsRace.Cells(BTNROW, COL0 + BC_LAPSIN).Value
    If Not IsError(v) Then
        If IsNumeric(v) And Not IsEmpty(v) Then n = Clamp(Int(CDbl(v) + 0.5), 1, 9)
    End If
    ReadLaps = n
    gLapsSeen = n
End Function

Private Sub ReadCells()
    Dim v As Variant, nv As Long, fp As Boolean
    On Error Resume Next
    ' LAPS applies from the next race
    v = wsRace.Cells(BTNROW, COL0 + BC_LAPSIN).Value
    If Not IsError(v) Then
        If IsNumeric(v) And Not IsEmpty(v) Then
            nv = Clamp(Int(CDbl(v) + 0.5), 1, 9)
            If nv <> gLapsSeen Then
                gLapsSeen = nv
                Msg "LAPS set to " & nv & ". It applies from the next race."
            End If
        End If
    End If
    ' Freeze Panes freezes the other racers
    If gAuto Then Exit Sub
    fp = gFrozen
    If ActiveWorkbook Is ThisWorkbook Then fp = ActiveWindow.FreezePanes
    If fp <> gFrozen Then
        gFrozen = fp
        If gFrozen Then
            gCheat(1) = gCheat(1) + 1
            Msg "Freeze Panes: every other racer is frozen. Unfreeze Panes to let them go."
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
    Dim ah As Long, tx As Double, i As Long
    ah = SegIdx(rDist(0) + SEGL * 9)
    i = SegIdx(rDist(0))
    tx = Clamp(-sCurve(ah) * 0.08, -0.42, 0.42) + sCurve(i) * 0.05
    If autoFall And Not sRailL(i) Then tx = -2
    kLeft = rX(0) > tx + 0.04
    kRight = rX(0) < tx - 0.04
    kUp = True
    kDown = False
End Sub

Private Function RowOf(ByVal r As Long) As Long
    Dim k As Long
    RowOf = 0
    For k = 0 To 5
        If rowRacer(k) = r Then RowOf = k
    Next
End Function

' mode 0: clean race on autopilot. mode 1: also tries every cheat through the cells.
' Returns a one-line summary; renders a frame every few seconds into the grid and
' copies it to the Data sheet (rows 2001 on: RGB, rows 6001 on: palette numbers).
Public Function CK_SelfTest(ByVal mode As Long, ByVal seconds As Double, ByVal shots As Long) As String
    Dim dt As Double, total As Long, every As Long, s As Long, shot As Long, stage As String, t As Double
    Dim ds As Object, fv() As Variant, iv() As Variant, i As Long, didA As Boolean, didB As Boolean, didC As Boolean
    Dim didD As Boolean, didE As Boolean, k As Long
    On Error GoTo Fail
    stage = "load"
    LoadData
    Set wsRace = ThisWorkbook.Worksheets(RACE_SHEET)
    Set ds = ThisWorkbook.Worksheets(DATA_SHEET)
    gAuto = True: gIsMac = False: gKeysOff = True: gAutoGas = False
    Rnd -1
    Randomize 7
    stage = "newrace"
    For i = 0 To 5
        rOver(i) = -1
    Next
    NewRace True
    ClearShadow
    ForceFullFrame
    WritePanel
    dt = 1 / 30
    total = CLng(seconds / dt)
    If shots > 0 Then every = total \ shots Else every = 0
    autoFall = False: autoFell = 0
    For s = 1 To total
        t = s * dt
        stage = "step " & s
        AutoPilot
        If mode = 1 Then
            If Not didA And t > 6 Then
                didA = True
                wsRace.Cells(TROW + 1 + RowOf(0), TC_SPEED).Value = 999
                WritePanel
            End If
            If Not didB And t > 8 Then
                didB = True
                k = 0
                If RowOf(0) = 0 Then k = 1
                wsRace.Cells(TROW + 1 + k, TC_SPEED).Value = 0
                WritePanel
            End If
            If Not didC And t > 9 Then
                didC = True
                rItem(0) = 1
                FireItem
                WritePanel
            End If
            If didC And Not didD And t > 9.1 Then
                didD = True
                For k = 0 To 2
                    If skOn(k) And skRes(k) = "" Then
                        If skTgt(k) = 5 Then
                            wsRace.Cells(TROW + 7 + k, TC_ITEM).Value = "Macro"
                        Else
                            wsRace.Cells(TROW + 7 + k, TC_ITEM).Value = "Hex"
                        End If
                    End If
                Next
                WritePanel
            End If
            If Not didE And t > 12 Then
                didE = True
                gFrozen = True
                gCheat(1) = gCheat(1) + 1
            End If
            If gFrozen And t > 15 Then gFrozen = False
            If Not sRailL(SegIdx(rDist(0))) And autoFell = 0 And t > 16 Then autoFall = True
            If autoFall And pFall > 0.5 Then
                autoFall = False
                autoFell = 1
                DoUndo
            End If
            If rItem(0) > 0 Then FireItem
        End If
        UpdateGame dt
        If s Mod 5 = 0 Then WritePanel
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
        If gState = 3 And doneT > 3 Then Exit For
    Next
    stage = "panel"
    WritePanel
    If gState = 3 Then ShowResults
    CK_SelfTest = "ok state=" & gState & " t=" & Format(raceT, "0.0") & " place=" & (gPlace(0) + 1) & _
        " lap=" & LapOf(0) & " dist=" & Format(rDist(0), "0") & " cheats=" & gCheat(0) & "," & gCheat(1) & "," & _
        gCheat(2) & "," & gCheat(3) & "," & gCheat(4) & " shots=" & shot & " fin=" & rFin(0) & _
        " ft=" & Format(rFt(0), "0.0") & " coins=" & rCoins & " order=" & rNm(gRank(0)) & ">" & rNm(gRank(1)) & ">" & _
        rNm(gRank(2)) & ">" & rNm(gRank(3)) & ">" & rNm(gRank(4)) & ">" & rNm(gRank(5)) & " msg=" & gMsg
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
