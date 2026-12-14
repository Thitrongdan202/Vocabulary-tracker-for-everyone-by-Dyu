Attribute VB_Name = "modTracker"
Option Explicit

' =============================================================================
' Vocabulary Tracker for Everyone by Dyu -- Unified 4-Sheet Pro Engine (v3.0)
' Works across ALL 10 templates (01-05 Cats & 06-10 Japanese Dogs)
'   - Strictly 4 sheets ONLY (ZERO _Database, ZERO _Calc tabs!)
'   - Single Source of Truth: Sheet 3 (Kho Tu Vung)
'   - Hidden config & Vietnamese UI strings live in Sheet 4 Cols AA:AB
'   - O(1) <5ms sprite switching via pre-placed named stack SPR_HERO_S0..S5
'   - Day navigation ([Prev] [Today] [Next]) reads & writes directly to Sheet 3
'   - Pastel celebration particle shower + mascot bounce + bottom-left toast
' =============================================================================

Private Const MSO_ROUNDED_RECT As Long = 5
Private Const MSO_OVAL As Long = 9
Private Const MSO_HEART As Long = 21
Private Const MSO_STAR_5 As Long = 92
Private Const MSO_STAR_4 As Long = 187
Private Const MSO_FALSE As Long = 0
Private Const MSO_TRUE As Long = -1

Private gUndoValid As Boolean
Private gUndoDate As Date
Private gUndoTarget As Long
Private gUndoChecks(1 To 10) As String
Private gUndoWords(1 To 10) As String
Private gUndoPhons(1 To 10) As String
Private gUndoMeans(1 To 10) As String
Private gLastCelebratedDate As Long
Private gToastDue As Double
Private gToastActive As Boolean

' =============================================================================
' SHEET & CONFIG HELPERS (100% PURE ASCII)
' =============================================================================
Private Function GetDash() As Worksheet
    Set GetDash = ThisWorkbook.Worksheets(2) ' Sheet 2: Cat/Dog Dashboard
End Function

Private Function GetVocab() As Worksheet
    Set GetVocab = ThisWorkbook.Worksheets(3) ' Sheet 3: Vocab Bank (Single Source)
End Function

Private Function GetStats() As Worksheet
    Set GetStats = ThisWorkbook.Worksheets(4) ' Sheet 4: Stats + Hidden Cfg (Cols AA:AB)
End Function

Private Function GetMsg(ByVal rowIdx As Long) As String
    On Error Resume Next
    GetMsg = CStr(GetStats().Cells(rowIdx, 28).Value2) ' Col AB (28)
    On Error GoTo 0
End Function

Private Function HexToRgb(ByVal hexStr As String, ByVal fallbackRgb As Long) As Long
    On Error GoTo BadHex
    Dim s As String
    s = Replace(Trim$(hexStr), "#", "")
    If Len(s) <> 6 Then GoTo BadHex
    HexToRgb = RGB(CLng("&H" & Left$(s, 2)), CLng("&H" & Mid$(s, 3, 2)), CLng("&H" & Right$(s, 2)))
    Exit Function
BadHex:
    HexToRgb = fallbackRgb
End Function

Private Function IsFXOn() As Boolean
    On Error Resume Next
    IsFXOn = (UCase$(Trim$(CStr(GetStats().Range("AB1").Value2))) <> "FALSE")
    On Error GoTo 0
End Function

Private Sub WaitSec(ByVal secs As Double)
    Dim t0 As Double, tNow As Double
    t0 = Timer
    Do
        DoEvents
        tNow = Timer
        If tNow < t0 Then tNow = tNow + 86400#
    Loop While (tNow - t0) < secs
End Sub

Private Function IsCheckedSymbol(ByVal v As Variant) As Boolean
    Dim s As String
    s = Trim$(CStr(v))
    If s = ChrW(&H2611) Or UCase$(s) = "TRUE" Or s = "1" Or UCase$(s) = "X" Then
        IsCheckedSymbol = True
    Else
        IsCheckedSymbol = False
    End If
End Function

Private Function GetDoneCount(ByVal wsDash As Worksheet) As Long
    Dim r As Long, cnt As Long
    cnt = 0
    For r = 16 To 25
        If IsCheckedSymbol(wsDash.Cells(r, 6).Value2) Then cnt = cnt + 1
    Next r
    GetDoneCount = cnt
End Function

Private Function GetDailyTarget(ByVal wsDash As Worksheet) As Long
    Dim t As Long
    t = CLng(Val(wsDash.Range("J8").Value2))
    If t < 6 Then t = 6
    If t > 10 Then t = 10
    GetDailyTarget = t
End Function

Private Function ComputeStage0to5(ByVal doneCnt As Long, ByVal targetCnt As Long) As Long
    Dim pct As Double
    If targetCnt <= 0 Then targetCnt = 8
    pct = CDbl(doneCnt) / CDbl(targetCnt)
    If doneCnt <= 0 Then
        ComputeStage0to5 = 0
    ElseIf pct >= 1# Then
        ComputeStage0to5 = 5
    ElseIf pct >= 0.85 Then
        ComputeStage0to5 = 4
    ElseIf pct >= 0.6 Then
        ComputeStage0to5 = 3
    ElseIf pct >= 0.35 Then
        ComputeStage0to5 = 2
    Else
        ComputeStage0to5 = 1
    End If
End Function

' =============================================================================
' WORKBOOK INIT & O(1) SPRITE SYNC (<5ms)
' =============================================================================
Public Sub InitTrackerWorkbook()
    On Error Resume Next
    CleanupAllFX
    SyncPetSprite False
    SyncFXButtonStyle
    SyncFlashcardButtons
    On Error GoTo 0
End Sub

Public Sub SyncPetSprite(ByVal allowCelebrate As Boolean)
    Dim wsDash As Worksheet
    Dim doneCnt As Long, targetCnt As Long, st As Long, k As Long
    Dim curDtKey As Long

    Set wsDash = GetDash()
    doneCnt = GetDoneCount(wsDash)
    targetCnt = GetDailyTarget(wsDash)
    st = ComputeStage0to5(doneCnt, targetCnt)

    On Error Resume Next
    For k = 0 To 5
        wsDash.Shapes("SPR_HERO_S" & CStr(k)).Visible = IIf(k = st, MSO_TRUE, MSO_FALSE)
    Next k
    On Error GoTo 0

    If allowCelebrate And st = 5 And IsFXOn() Then
        curDtKey = 0
        If IsDate(wsDash.Range("G8").Value) Then curDtKey = CLng(CDate(wsDash.Range("G8").Value))
        If curDtKey <> gLastCelebratedDate Then
            gLastCelebratedDate = curDtKey
            PlayPetCelebration wsDash, "SPR_HERO_S5", GetMsg(10)
        End If
    End If
End Sub

' =============================================================================
' UNDO CAPTURE & RESTORE
' =============================================================================
Private Sub CaptureUndo(ByVal wsDash As Worksheet)
    Dim i As Long
    On Error Resume Next
    If IsDate(wsDash.Range("G8").Value) Then
        gUndoDate = CDate(wsDash.Range("G8").Value)
    Else
        gUndoDate = Date
    End If
    gUndoTarget = GetDailyTarget(wsDash)
    For i = 1 To 10
        gUndoChecks(i) = CStr(wsDash.Cells(15 + i, 6).Value2)
        gUndoWords(i) = CStr(wsDash.Cells(15 + i, 7).Value2)
        gUndoPhons(i) = CStr(wsDash.Cells(15 + i, 9).Value2)
        gUndoMeans(i) = CStr(wsDash.Cells(15 + i, 11).Value2)
    Next i
    gUndoValid = True
    On Error GoTo 0
End Sub

Public Sub BtnUndoLast()
    If Not gUndoValid Then
        ShowToast GetDash(), GetMsg(16)
        Exit Sub
    End If
    Dim wsDash As Worksheet, i As Long
    Set wsDash = GetDash()
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    On Error GoTo SafeOut
    wsDash.Range("G8").Value = gUndoDate
    wsDash.Range("J8").Value = gUndoTarget
    For i = 1 To 10
        wsDash.Cells(15 + i, 6).Value = gUndoChecks(i)
        wsDash.Cells(15 + i, 7).Value = gUndoWords(i)
        wsDash.Cells(15 + i, 9).Value = gUndoPhons(i)
        wsDash.Cells(15 + i, 11).Value = gUndoMeans(i)
    Next i
    SyncDashboardToVocab wsDash
    Application.Calculate
    SyncPetSprite False
    ShowToast wsDash, GetMsg(15)
SafeOut:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
End Sub

' =============================================================================
' SYNC DIRECTLY WITH SHEET 3 (KHO TU VUNG -- NO _Database NEEDED!)
' =============================================================================
Public Sub SyncDashboardToVocab(ByVal wsDash As Worksheet)
    Dim wsVoc As Worksheet
    Dim curDt As Date, i As Long, r As Long, lastRow As Long, foundRow As Long
    Dim wTxt As String, isDone As Boolean
    Dim lblMaster As String, lblNew As String

    Set wsVoc = GetVocab()
    lblMaster = GetMsg(24) ' "Thuoc long" in Unicode Vietnamese
    lblNew = GetMsg(25)    ' "Moi hoc" in Unicode Vietnamese

    If IsDate(wsDash.Range("G8").Value) Then
        curDt = CDate(wsDash.Range("G8").Value)
    Else
        curDt = Date
    End If

    lastRow = wsVoc.Cells(wsVoc.Rows.Count, 3).End(xlUp).Row
    If lastRow < 8 Then lastRow = 8

    For i = 1 To 10
        wTxt = Trim$(CStr(wsDash.Cells(15 + i, 7).Value2))
        If Len(wTxt) > 0 Then
            isDone = IsCheckedSymbol(wsDash.Cells(15 + i, 6).Value2)
            foundRow = 0
            For r = 8 To lastRow
                If StrComp(Trim$(CStr(wsVoc.Cells(r, 3).Value2)), wTxt, vbTextCompare) = 0 Then
                    foundRow = r
                    Exit For
                End If
            Next r
            If foundRow > 0 Then
                wsVoc.Cells(foundRow, 9).Value = curDt
                wsVoc.Cells(foundRow, 10).Value = IIf(isDone, lblMaster, lblNew)
                If isDone And Val(wsVoc.Cells(foundRow, 11).Value2) < 1 Then
                    wsVoc.Cells(foundRow, 11).Value = 1
                End If
            End If
        End If
    Next i
End Sub

Public Sub LoadDateFromVocab(ByVal wsDash As Worksheet, ByVal targetDt As Date)
    Dim wsVoc As Worksheet
    Dim lastRow As Long, r As Long, slot As Long
    Dim lblMaster As String
    Dim isMastered As Boolean

    Set wsVoc = GetVocab()
    lblMaster = GetMsg(24)
    lastRow = wsVoc.Cells(wsVoc.Rows.Count, 3).End(xlUp).Row
    If lastRow < 8 Then lastRow = 8

    slot = 0
    ' Pass 1: load words studied on targetDt directly from Kho Tu Vung
    For r = 8 To lastRow
        If Len(Trim$(CStr(wsVoc.Cells(r, 3).Value2))) > 0 And IsDate(wsVoc.Cells(r, 9).Value) Then
            If CLng(CDate(wsVoc.Cells(r, 9).Value)) = CLng(targetDt) Then
                slot = slot + 1
                If slot > 10 Then Exit For
                isMastered = (StrComp(Trim$(CStr(wsVoc.Cells(r, 10).Value2)), lblMaster, vbTextCompare) = 0)
                wsDash.Cells(15 + slot, 6).Value = IIf(isMastered, ChrW(&H2611), ChrW(&H2610))
                wsDash.Cells(15 + slot, 7).Value = wsVoc.Cells(r, 3).Value2
                wsDash.Cells(15 + slot, 9).Value = wsVoc.Cells(r, 4).Value2
                wsDash.Cells(15 + slot, 11).Value = wsVoc.Cells(r, 6).Value2
            End If
        End If
    Next r

    ' Pass 2: clear remaining unused slots neatly (unchecked)
    Do While slot < 10
        slot = slot + 1
        wsDash.Cells(15 + slot, 6).Value = ChrW(&H2610)
        wsDash.Cells(15 + slot, 7).Value = ""
        wsDash.Cells(15 + slot, 9).Value = ""
        wsDash.Cells(15 + slot, 11).Value = ""
    Loop
End Sub

' =============================================================================
' DASHBOARD CHECKBOX EVENTS & DAY NAVIGATION
' =============================================================================
Public Sub HandleDashChange(ByVal wsDash As Worksheet, ByVal Target As Range)
    On Error GoTo SafeOut
    If Not Intersect(Target, wsDash.Range("F16:F25,J8")) Is Nothing Then
        Application.EnableEvents = False
        SyncDashboardToVocab wsDash
        Application.Calculate
        SyncPetSprite True
        Application.EnableEvents = True
    ElseIf Not Intersect(Target, wsDash.Range("G8")) Is Nothing Then
        Application.EnableEvents = False
        If IsDate(wsDash.Range("G8").Value) Then
            LoadDateFromVocab wsDash, CDate(wsDash.Range("G8").Value)
        End If
        Application.Calculate
        SyncPetSprite False
        Application.EnableEvents = True
    End If
    Exit Sub
SafeOut:
    Application.EnableEvents = True
End Sub

Public Sub HandleDashClickCheck(ByVal wsDash As Worksheet, ByVal Target As Range)
    On Error GoTo SafeOut
    If Target.CountLarge > 1 Then Exit Sub
    If Intersect(Target, wsDash.Range("F16:F25")) Is Nothing Then Exit Sub

    CaptureUndo wsDash
    Application.EnableEvents = False
    If IsCheckedSymbol(Target.Value2) Then
        Target.Value = ChrW(&H2610)
        gLastCelebratedDate = 0
    Else
        Target.Value = ChrW(&H2611)
    End If
    SyncDashboardToVocab wsDash
    Application.Calculate
    SyncPetSprite True
SafeOut:
    Application.EnableEvents = True
End Sub

Public Sub BtnPrevDay()
    NavigateDay -1
End Sub

Public Sub BtnToday()
    NavigateToDate Date
End Sub

Public Sub BtnNextDay()
    NavigateDay 1
End Sub

Private Sub NavigateDay(ByVal deltaDays As Long)
    Dim wsDash As Worksheet, curDt As Date
    Set wsDash = GetDash()
    If IsDate(wsDash.Range("G8").Value) Then
        curDt = CDate(wsDash.Range("G8").Value)
    Else
        curDt = Date
    End If
    NavigateToDate DateAdd("d", deltaDays, curDt)
End Sub

Private Sub NavigateToDate(ByVal newDt As Date)
    Dim wsDash As Worksheet
    Set wsDash = GetDash()

    CaptureUndo wsDash
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    On Error GoTo SafeOut

    SyncDashboardToVocab wsDash
    wsDash.Range("G8").Value = newDt
    LoadDateFromVocab wsDash, newDt
    gLastCelebratedDate = 0
    Application.Calculate
    SyncPetSprite False
    ShowToast wsDash, GetMsg(11) & " " & Format$(newDt, "dd/mm/yyyy")

SafeOut:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
End Sub

' =============================================================================
' FX TOGGLE & FLASHCARD ROUNDED PILL BUTTONS
' =============================================================================
Public Sub BtnToggleFX()
    Dim curOn As Boolean
    curOn = IsFXOn()
    GetStats().Range("AB1").Value = Not curOn
    SyncFXButtonStyle
    ShowToast GetDash(), IIf(Not curOn, GetMsg(12), GetMsg(13))
End Sub

Public Sub SyncFXButtonStyle()
    On Error Resume Next
    Dim wsDash As Worksheet, shp As Shape, isOn As Boolean
    Set wsDash = GetDash()
    Set shp = wsDash.Shapes("BTN_FX_TOGGLE")
    If shp Is Nothing Then Exit Sub
    isOn = IsFXOn()
    shp.TextFrame2.TextRange.Text = IIf(isOn, GetMsg(6), GetMsg(7))
    shp.Fill.ForeColor.RGB = IIf(isOn, HexToRgb(GetMsg(26), RGB(255, 214, 227)), HexToRgb(GetMsg(4), RGB(255, 245, 248)))
    shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = HexToRgb(GetMsg(5), RGB(78, 54, 46))
    On Error GoTo 0
End Sub

Public Sub BtnToggleHideMeaning()
    Dim wsSt As Worksheet, cur As Boolean
    Set wsSt = GetStats()
    cur = (UCase$(Trim$(CStr(wsSt.Range("AB18").Value2))) = "TRUE")
    wsSt.Range("AB18").Value = Not cur
    SyncFlashcardButtons
    Application.Calculate
End Sub

Public Sub BtnToggleHideWord()
    Dim wsSt As Worksheet, cur As Boolean
    Set wsSt = GetStats()
    cur = (UCase$(Trim$(CStr(wsSt.Range("AB19").Value2))) = "TRUE")
    wsSt.Range("AB19").Value = Not cur
    SyncFlashcardButtons
    Application.Calculate
End Sub

Public Sub SyncFlashcardButtons()
    On Error Resume Next
    Dim wsVoc As Worksheet, wsSt As Worksheet
    Dim hideM As Boolean, hideW As Boolean
    Dim shpM As Shape, shpW As Shape
    Dim cAccent As Long, cSoft As Long, cDark As Long

    Set wsVoc = GetVocab()
    Set wsSt = GetStats()
    hideM = (UCase$(Trim$(CStr(wsSt.Range("AB18").Value2))) = "TRUE")
    hideW = (UCase$(Trim$(CStr(wsSt.Range("AB19").Value2))) = "TRUE")
    cAccent = HexToRgb(GetMsg(2), RGB(217, 107, 138))
    cSoft = HexToRgb(GetMsg(4), RGB(255, 245, 248))
    cDark = HexToRgb(GetMsg(5), RGB(78, 54, 46))

    Set shpM = wsVoc.Shapes("BTN_HIDE_MEANING")
    If Not shpM Is Nothing Then
        shpM.TextFrame2.TextRange.Text = IIf(hideM, GetMsg(21), GetMsg(20))
        shpM.Fill.ForeColor.RGB = IIf(hideM, cAccent, cSoft)
        shpM.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = IIf(hideM, RGB(255, 255, 255), cDark)
    End If

    Set shpW = wsVoc.Shapes("BTN_HIDE_WORD")
    If Not shpW Is Nothing Then
        shpW.TextFrame2.TextRange.Text = IIf(hideW, GetMsg(23), GetMsg(22))
        shpW.Fill.ForeColor.RGB = IIf(hideW, cAccent, cSoft)
        shpW.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = IIf(hideW, RGB(255, 255, 255), cDark)
    End If
    On Error GoTo 0
End Sub

Public Sub BtnDemoCelebrate()
    Dim wsDash As Worksheet
    Set wsDash = GetDash()
    wsDash.Activate
    SyncPetSprite False
    PlayPetCelebration wsDash, "SPR_HERO_S5", GetMsg(10)
End Sub

' =============================================================================
' CELEBRATION PARTICLE SHOWER + MASCOT BOUNCE + BOTTOM-LEFT TOAST
' =============================================================================
Public Sub CleanupParticles(ByVal ws As Worksheet)
    If ws Is Nothing Then Exit Sub
    On Error Resume Next
    Dim i As Long
    For i = ws.Shapes.Count To 1 Step -1
        If Left$(ws.Shapes(i).Name, 7) = "FX_PET_" Then
            ws.Shapes(i).Delete
        End If
    Next i
    On Error GoTo 0
End Sub

Public Sub DismissToast()
    On Error Resume Next
    If gToastActive Then
        Application.OnTime EarliestTime:=gToastDue, Procedure:="DismissToast", Schedule:=False
        gToastActive = False
    End If
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        ws.Shapes("FX_TOAST").Delete
    Next ws
    On Error GoTo 0
End Sub

Public Sub CleanupAllFX()
    On Error Resume Next
    DismissToast
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        CleanupParticles ws
    Next ws
    On Error GoTo 0
End Sub

Public Sub ShowToast(ByVal ws As Worksheet, ByVal msgText As String)
    If ws Is Nothing Or Len(Trim$(msgText)) = 0 Then Exit Sub
    On Error GoTo SafeExit
    DismissToast

    Dim tW As Single, tH As Single, tL As Single, tT As Single
    tW = 370!: tH = 38!
    On Error Resume Next
    Dim vr As Range
    Set vr = ActiveWindow.VisibleRange
    If Not vr Is Nothing Then
        tL = vr.Left + 16!
        tT = vr.Top + vr.Height - tH - 22!
    Else
        tL = 18!: tT = 360!
    End If
    On Error GoTo SafeExit

    Dim toast As Shape
    Set toast = ws.Shapes.AddShape(MSO_ROUNDED_RECT, tL, tT, tW, tH)
    toast.Name = "FX_TOAST"
    toast.Adjustments(1) = 0.44
    toast.Fill.Solid
    toast.Fill.ForeColor.RGB = HexToRgb(GetMsg(3), RGB(168, 69, 100))
    toast.Line.Visible = MSO_TRUE
    toast.Line.ForeColor.RGB = RGB(255, 255, 255)
    toast.Line.Weight = 1.4
    With toast.TextFrame2
        .WordWrap = MSO_TRUE
        .VerticalAnchor = 3
        .MarginLeft = 10: .MarginRight = 10
        With .TextRange
            .Text = msgText
            .ParagraphFormat.Alignment = 2
            With .Font
                .Name = "Be Vietnam Pro"
                .Size = 9.5
                .Bold = MSO_TRUE
                .Fill.ForeColor.RGB = RGB(255, 255, 255)
            End With
        End With
    End With
    gToastDue = Now + TimeSerial(0, 0, 3)
    gToastActive = True
    Application.OnTime EarliestTime:=gToastDue, Procedure:="DismissToast", Schedule:=True
SafeExit:
End Sub

Private Sub PlayMascotBounce(ByVal ws As Worksheet, ByVal shpName As String)
    Dim shp As Shape
    On Error Resume Next
    Set shp = ws.Shapes(shpName)
    On Error GoTo 0
    If shp Is Nothing Then Exit Sub

    Dim oL As Single, oT As Single, oW As Single, oH As Single, cx As Single, cy As Single
    oL = shp.Left: oT = shp.Top: oW = shp.Width: oH = shp.Height
    cx = oL + oW / 2!: cy = oT + oH / 2!

    On Error GoTo RestorePos
    Application.ScreenUpdating = True
    Dim fr As Variant, i As Long
    fr = Array(1#, 1.12, 0.94, 1.07, 1#)
    For i = LBound(fr) To UBound(fr)
        shp.Width = CSng(oW * CDbl(fr(i)))
        shp.Height = CSng(oH * CDbl(fr(i)))
        shp.Left = cx - shp.Width / 2!
        shp.Top = cy - shp.Height / 2!
        WaitSec 0.04
    Next i
RestorePos:
    On Error Resume Next
    shp.Width = oW: shp.Height = oH: shp.Left = oL: shp.Top = oT
    On Error GoTo 0
End Sub

Public Sub PlayPetCelebration(ByVal ws As Worksheet, ByVal anchorName As String, ByVal toastMsg As String)
    If Not IsFXOn() Then Exit Sub
    CleanupParticles ws
    ShowToast ws, toastMsg
    PlayMascotBounce ws, anchorName

    Dim cx As Single, cy As Single, vL As Single, vT As Single, vW As Single, vH As Single
    On Error Resume Next
    Dim vr As Range
    Set vr = ActiveWindow.VisibleRange
    If Not vr Is Nothing Then
        vL = vr.Left: vT = vr.Top: vW = vr.Width: vH = vr.Height
    Else
        vL = 20!: vT = 20!: vW = 760!: vH = 440!
    End If
    Dim aShp As Shape
    Set aShp = ws.Shapes(anchorName)
    If Not aShp Is Nothing Then
        cx = aShp.Left + aShp.Width / 2!
        cy = aShp.Top + aShp.Height / 2!
    Else
        cx = vL + 160!: cy = vT + 220!
    End If
    On Error GoTo WipeFX

    Const N_BURST As Long = 12
    Const N_FALL As Long = 14
    Dim bShp(1 To N_BURST) As Shape
    Dim bVx(1 To N_BURST) As Single, bVy(1 To N_BURST) As Single, bSz(1 To N_BURST) As Single
    Dim fShp(1 To N_FALL) As Shape
    Dim fX(1 To N_FALL) As Single, fY(1 To N_FALL) As Single, fVx(1 To N_FALL) As Single, fVy(1 To N_FALL) As Single

    Dim pal As Variant
    pal = Array(HexToRgb(GetMsg(2), RGB(217, 107, 138)), RGB(255, 224, 112), _
                RGB(255, 179, 204), RGB(167, 232, 189), RGB(180, 166, 238), RGB(140, 200, 245))

    Application.ScreenUpdating = False
    Dim k As Long, ang As Double, spd As Single, sk As Long
    For k = 1 To N_BURST
        ang = (k - 1) * (6.2831853# / CDbl(N_BURST)) + 0.15#
        spd = 2.8! + CSng(k Mod 3) * 1.2!
        bVx(k) = CSng(Cos(ang) * spd)
        bVy(k) = CSng(Sin(ang) * spd - 1#)
        bSz(k) = 9! + CSng(k Mod 3) * 3!
        If (k Mod 3) = 0 Then
            sk = MSO_HEART
        ElseIf (k Mod 2) = 0 Then
            sk = MSO_STAR_5
        Else
            sk = MSO_STAR_4
        End If
        Set bShp(k) = ws.Shapes.AddShape(sk, cx - bSz(k) / 2!, cy - bSz(k) / 2!, bSz(k), bSz(k))
        bShp(k).Name = "FX_PET_B_" & CStr(k)
        bShp(k).Fill.Solid
        bShp(k).Fill.ForeColor.RGB = CLng(pal((k - 1) Mod 6))
        bShp(k).Line.Visible = MSO_FALSE
    Next k

    For k = 1 To N_FALL
        fX(k) = vL + 24! + (vW - 48!) * (CSng((k * 43) Mod 89) / 89!)
        fY(k) = vT + 10! + (vH * 0.3!) * (CSng((k * 17) Mod 41) / 41!)
        fVx(k) = 1.4! + CSng(k Mod 3) * 0.8!
        fVy(k) = 4.4! + CSng(k Mod 4) * 1.6!
        Set fShp(k) = ws.Shapes.AddShape(MSO_OVAL, fX(k), fY(k), 10!, 6.5!)
        fShp(k).Name = "FX_PET_F_" & CStr(k)
        fShp(k).Fill.Solid
        fShp(k).Fill.ForeColor.RGB = CLng(pal(k Mod 6))
        fShp(k).Line.Visible = MSO_FALSE
    Next k
    Application.ScreenUpdating = True

    Dim fr As Long, sc As Single
    For fr = 1 To 26
        sc = CSng(1# - CDbl(fr) / 32#)
        If sc < 0.18! Then sc = 0.18!
        For k = 1 To N_BURST
            bShp(k).Left = bShp(k).Left + bVx(k)
            bShp(k).Top = bShp(k).Top + bVy(k) + CSng(fr) * 0.06!
            bShp(k).Width = bSz(k) * sc
            bShp(k).Height = bSz(k) * sc
        Next k
        For k = 1 To N_FALL
            fX(k) = fX(k) + fVx(k) + CSng(Sin(CDbl(k) + CDbl(fr) * 0.35#) * 2.1!)
            fY(k) = fY(k) + fVy(k)
            If fY(k) > vT + vH - 20! Then fY(k) = vT + 10!
            fShp(k).Left = fX(k)
            fShp(k).Top = fY(k)
            fShp(k).Rotation = CSng((fr * 16 + k * 24) Mod 360)
        Next k
        WaitSec 0.05
    Next fr

WipeFX:
    CleanupParticles ws
End Sub
