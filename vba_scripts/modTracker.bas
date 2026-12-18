Attribute VB_Name = "modTracker"
Option Explicit

' =============================================================================
' Vocabulary Tracker for Everyone by Dyu -- Unified Ease-Out Tween Engine (v6.0)
' Works identically across ALL 20 ProMacro templates (01-20):
'   - Millisecond clock (GetTickCount64 on Win64, GetTickCount Win32, Timer Mac)
'   - Ease-Out Cubic: eased = 1 - (1 - t)^3 (250ms, 14 frames, ~18ms/frame)
'   - Instant rapid-click interruption via `gAnimToken` (seamless mid-flight handoff)
'   - Dedicated `xlSheetVeryHidden` `_Calc` display buffer for zero-recalc chart tweening
'   - Pet `PetStage_0..5` (msoShapeRectangle + Fill.UserPicture) Cross-Fade + Soft Bounce
'   - Same-stage micro-hop + 100% double-hop celebration + FX_PET_HALO fade-in
'   - FX: TAT -> instant zero-loop snap!
'   - 100% pure ASCII source; reads all Vietnamese Unicode text & colors from Col AA:AB!
' =============================================================================

#If Mac Then
#ElseIf VBA7 Then
    #If Win64 Then
        Private Declare PtrSafe Function GetTickCount64 Lib "kernel32" () As LongLong
    #Else
        Private Declare PtrSafe Function GetTickCount Lib "kernel32" () As Long
    #End If
#Else
    Private Declare Function GetTickCount Lib "kernel32" () As Long
#End If

Private Const MSO_ROUNDED_RECT As Long = 5
Private Const MSO_FALSE As Long = 0
Private Const MSO_TRUE As Long = -1
Private Const XL_CALC_AUTO As Long = -4105
Private Const XL_CALC_MANUAL As Long = -4135
Private Const XL_SHEET_VERY_HIDDEN As Long = 2
Private Const PI_VAL As Double = 3.14159265358979

Private Const ANIM_DURATION_MS As Double = 250#
Private Const ANIM_CELEB_MS As Double = 300#
Private Const ANIM_FRAMES As Long = 14

Private gAnimToken As Long
Private gUndoValid As Boolean
Private gUndoDate As Date
Private gUndoTarget As Long
Private gUndoChecks(1 To 10) As Boolean
Private gUndoWords(1 To 10) As String
Private gUndoPhons(1 To 10) As String
Private gUndoMeans(1 To 10) As String
Private gLastCelebratedDate As Long
Private gToastDue As Double
Private gToastActive As Boolean
Private gBusy As Boolean
Private gDiceSpin As Long
Private gCurrentStage As Long

' =============================================================================
' MILLISECOND CLOCK & SHEET / CONFIG HELPERS (100% PURE ASCII)
' =============================================================================
Private Function NowMs() As Double
    #If Mac Then
        NowMs = Timer * 1000#
    #ElseIf VBA7 Then
        #If Win64 Then
            NowMs = CDbl(GetTickCount64())
        #Else
            NowMs = CDbl(GetTickCount() And &H7FFFFFFF)
        #End If
    #Else
        NowMs = CDbl(GetTickCount() And &H7FFFFFFF)
    #End If
End Function

Private Function EaseOutCubic(ByVal t As Double) As Double
    If t <= 0# Then
        EaseOutCubic = 0#
    ElseIf t >= 1# Then
        EaseOutCubic = 1#
    Else
        EaseOutCubic = 1# - ((1# - t) ^ 3)
    End If
End Function

Private Function GetDash() As Worksheet
    Set GetDash = ThisWorkbook.Worksheets(2)
End Function

Private Function GetVocab() As Worksheet
    Set GetVocab = ThisWorkbook.Worksheets(3)
End Function

Private Function GetStats() As Worksheet
    Set GetStats = ThisWorkbook.Worksheets(4)
End Function

Private Function GetHistory() As Worksheet
    On Error Resume Next
    Set GetHistory = ThisWorkbook.Worksheets("_History")
    On Error GoTo 0
End Function

Private Function GetCalc() As Worksheet
    On Error Resume Next
    Set GetCalc = ThisWorkbook.Worksheets("_Calc")
    On Error GoTo 0
End Function

Private Function GetMsg(ByVal rowIdx As Long) As String
    On Error Resume Next
    GetMsg = CStr(GetStats().Cells(rowIdx, 28).Value2)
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

Private Function IsCheckedVal(ByVal v As Variant) As Boolean
    If IsError(v) Or IsEmpty(v) Then
        IsCheckedVal = False
    ElseIf VarType(v) = vbBoolean Then
        IsCheckedVal = CBool(v)
    Else
        Dim s As String
        s = Trim$(CStr(v))
        If UCase$(s) = "TRUE" Or s = ChrW(&H2611) Or s = ChrW(&H2713) Or s = "1" Or UCase$(s) = "X" Then
            IsCheckedVal = True
        Else
            IsCheckedVal = False
        End If
    End If
End Function

Private Function SafeDbl(ByVal v As Variant, Optional ByVal fallback As Double = 0#) As Double
    If IsError(v) Or IsEmpty(v) Then
        SafeDbl = fallback
    ElseIf IsNumeric(v) Then
        SafeDbl = CDbl(v)
    Else
        SafeDbl = fallback
    End If
End Function

Private Function GetDoneCount(ByVal wsDash As Worksheet) As Long
    Dim vals As Variant, wVals As Variant, r As Long, cnt As Long
    vals = wsDash.Range("F16:F25").Value2
    wVals = wsDash.Range("G16:G25").Value2
    cnt = 0
    For r = 1 To 10
        If Len(Trim$(CStr(wVals(r, 1)))) > 0 Then
            If IsCheckedVal(vals(r, 1)) Then cnt = cnt + 1
        End If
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
    ElseIf pct >= 0.8 Then
        ComputeStage0to5 = 4
    ElseIf pct >= 0.6 Then
        ComputeStage0to5 = 3
    ElseIf pct >= 0.35 Then
        ComputeStage0to5 = 2
    ElseIf pct >= 0.1 Then
        ComputeStage0to5 = 1
    Else
        ComputeStage0to5 = 0
    End If
End Function

Private Function FindVocabRow(ByVal wsVoc As Worksheet, ByVal wordText As String) As Long
    Dim lastVoc As Long, r As Long, target As String, arr As Variant
    target = Trim$(wordText)
    If Len(target) = 0 Then Exit Function
    lastVoc = wsVoc.Cells(wsVoc.Rows.Count, 3).End(xlUp).Row
    If lastVoc < 8 Then Exit Function
    If lastVoc = 8 Then
        If StrComp(Trim$(CStr(wsVoc.Cells(8, 3).Value2)), target, vbTextCompare) = 0 Then FindVocabRow = 8
        Exit Function
    End If
    arr = wsVoc.Range("C8:C" & CStr(lastVoc)).Value2
    For r = 1 To UBound(arr, 1)
        If StrComp(Trim$(CStr(arr(r, 1))), target, vbTextCompare) = 0 Then
            FindVocabRow = 7 + r
            Exit Function
        End If
    Next r
End Function

Private Sub ReadPetBaseRect(ByVal wsDash As Worksheet, ByVal wsCalc As Worksheet, ByRef bL As Single, ByRef bT As Single, ByRef bW As Single, ByRef bH As Single)
    On Error Resume Next
    If Not wsCalc Is Nothing Then
        bL = CSng(SafeDbl(wsCalc.Range("R2").Value2, 0#))
        bT = CSng(SafeDbl(wsCalc.Range("S2").Value2, 0#))
        bW = CSng(SafeDbl(wsCalc.Range("T2").Value2, 0#))
        bH = CSng(SafeDbl(wsCalc.Range("U2").Value2, 0#))
    End If
    If bW <= 10! Or bH <= 10! Then
        Dim s0 As Shape
        Set s0 = wsDash.Shapes("PetStage_5")
        If Not s0 Is Nothing Then
            bL = s0.Left: bT = s0.Top: bW = s0.Width: bH = s0.Height
        End If
    End If
    On Error GoTo 0
End Sub

Private Function DetectVisibleStage(ByVal wsDash As Worksheet) As Long
    Dim k As Long, shp As Shape
    On Error Resume Next
    If gCurrentStage >= 0 And gCurrentStage <= 5 Then
        DetectVisibleStage = gCurrentStage
        Exit Function
    End If
    For k = 5 To 0 Step -1
        Set shp = wsDash.Shapes("PetStage_" & CStr(k))
        If Not shp Is Nothing Then
            If shp.Visible = MSO_TRUE Then
                DetectVisibleStage = k
                Exit Function
            End If
        End If
    Next k
    DetectVisibleStage = 5
    On Error GoTo 0
End Function

' =============================================================================
' PASTEL ROUNDED CHECKBOX SHAPE SYNC (13.5x13.5pt, O(1))
' =============================================================================
Public Sub SyncOneCheckShape(ByVal wsDash As Worksheet, ByVal shpName As String, ByVal isChecked As Boolean)
    On Error GoTo SafeOut
    Dim shp As Shape
    Set shp = wsDash.Shapes(shpName)
    If shp Is Nothing Then Exit Sub

    Dim curHasTick As Boolean
    curHasTick = (Len(shp.TextFrame2.TextRange.Text) > 0)
    If curHasTick = isChecked Then Exit Sub

    Dim cAccent As Long, cBoxOff As Long
    cAccent = HexToRgb(GetMsg(2), RGB(217, 107, 138))
    cBoxOff = HexToRgb(GetMsg(36), RGB(217, 167, 183))

    If isChecked Then
        shp.Fill.ForeColor.RGB = cAccent
        shp.Line.ForeColor.RGB = cAccent
        shp.TextFrame2.TextRange.Text = ChrW(&H2713)
    Else
        shp.Fill.ForeColor.RGB = RGB(255, 255, 255)
        shp.Line.ForeColor.RGB = cBoxOff
        shp.TextFrame2.TextRange.Text = ""
    End If
SafeOut:
End Sub

Public Sub SyncAllCheckShapes(ByVal wsDash As Worksheet)
    Dim i As Long, vals As Variant
    On Error Resume Next
    vals = wsDash.Range("F16:F25").Value2
    For i = 1 To 10
        SyncOneCheckShape wsDash, "CHK_DAY_" & CStr(i), IsCheckedVal(vals(i, 1))
    Next i
    vals = wsDash.Range("B30:B35").Value2
    For i = 1 To 6
        SyncOneCheckShape wsDash, "CHK_SRS_" & CStr(i), IsCheckedVal(vals(i, 1))
    Next i
    On Error GoTo 0
End Sub

' =============================================================================
' INSTANT SNAP OF _Calc DISPLAY BUFFER + PET STAGE (USED AT INIT / FX:OFF / END)
' =============================================================================
Public Sub SnapAllDisplayToTargets(ByVal wsDash As Worksheet)
    Dim wsCalc As Worksheet, wsSt As Worksheet
    Set wsCalc = GetCalc()
    Set wsSt = GetStats()

    Dim doneCnt As Long, targetCnt As Long, st As Long
    doneCnt = GetDoneCount(wsDash)
    targetCnt = GetDailyTarget(wsDash)
    st = ComputeStage0to5(doneCnt, targetCnt)

    If Not wsCalc Is Nothing Then
        Dim tPct As Double, tWords As Double, tMo As Double, prevCum As Double
        Dim tNew As Double, tRev As Double, tMas As Double, tCumM As Double, tCumL As Double
        Dim tv As Variant
        tv = wsCalc.Range("V2:V10").Value2
        tPct = SafeDbl(tv(1, 1), 0#)
        If tPct < 0# Then tPct = 0#
        If tPct > 1# Then tPct = 1#
        tWords = SafeDbl(tv(2, 1), CDbl(doneCnt))
        tMo = SafeDbl(tv(3, 1), 0#)
        If tMo < 0# Then tMo = 0#
        If tMo > 1# Then tMo = 1#
        prevCum = SafeDbl(tv(4, 1), 0#)
        tNew = SafeDbl(tv(5, 1), 0#)
        tRev = SafeDbl(tv(6, 1), 0#)
        tMas = SafeDbl(tv(7, 1), 0#)
        tCumM = SafeDbl(tv(8, 1), 0#)
        tCumL = SafeDbl(tv(9, 1), 0#)

        wsCalc.Range("B2").Value = tPct
        wsCalc.Range("B3").Value = 1# - tPct
        wsCalc.Range("B5").Value = tPct
        wsCalc.Range("B6").Value = 1# - tPct
        wsCalc.Range("B7").Value = 1#
        wsCalc.Range("D2").Value = tMo
        wsCalc.Range("D3").Value = 1# - tMo
        wsCalc.Range("F31").Value = tWords
        wsCalc.Range("G31").Value = prevCum + tWords
        wsCalc.Range("J2").Value = tNew
        wsCalc.Range("J3").Value = tRev
        wsCalc.Range("J4").Value = tMas
        wsCalc.Range("K31").Value = tCumM
        wsCalc.Range("L31").Value = tCumL
        wsCalc.Range("H2:H6").Value = wsSt.Range("E13:E17").Value
        wsCalc.Range("I2:I6").Value = wsSt.Range("H13:H17").Value
        wsCalc.Range("M2:O6").Value = wsSt.Range("AQ13:AS17").Value
    End If

    Dim bL As Single, bT As Single, bW As Single, bH As Single
    ReadPetBaseRect wsDash, wsCalc, bL, bT, bW, bH

    On Error Resume Next
    Dim k As Long, shp As Shape
    For k = 0 To 5
        Set shp = wsDash.Shapes("PetStage_" & CStr(k))
        If Not shp Is Nothing Then
            If bW > 10! And bH > 10! Then
                shp.Left = bL: shp.Top = bT: shp.Width = bW: shp.Height = bH
            End If
            shp.Fill.Transparency = 0!
            shp.Visible = IIf(k = st, MSO_TRUE, MSO_FALSE)
        End If
    Next k
    gCurrentStage = st

    Dim halo As Shape
    Set halo = wsDash.Shapes("FX_PET_HALO")
    If Not halo Is Nothing Then
        If doneCnt >= targetCnt And IsFXOn() Then
            halo.Line.Transparency = 0!
            halo.Visible = MSO_TRUE
        Else
            halo.Visible = MSO_FALSE
        End If
    End If
    On Error GoTo 0
End Sub

' =============================================================================
' UNIFIED EASE-OUT CUBIC TWEEN ENGINE (CHARTS + PET CROSS-FADE + SOFT BOUNCE)
' =============================================================================
Public Sub RunUnifiedTween(ByVal myToken As Long, ByVal prevDone As Long, Optional ByVal forceCelebrate As Boolean = False)
    Dim wsDash As Worksheet, wsCalc As Worksheet, wsSt As Worksheet
    Set wsDash = GetDash()
    Set wsCalc = GetCalc()
    Set wsSt = GetStats()

    ' Step 1: Ensure live target formulas are up to date ONCE before entering Manual calc mode
    Application.Calculation = XL_CALC_AUTO
    Application.Calculate

    Dim doneCnt As Long, targetCnt As Long, newStage As Long, oldStage As Long
    doneCnt = GetDoneCount(wsDash)
    targetCnt = GetDailyTarget(wsDash)
    newStage = ComputeStage0to5(doneCnt, targetCnt)
    oldStage = DetectVisibleStage(wsDash)
    If forceCelebrate Then newStage = 5

    ' If FX is OFF or _Calc missing -> instant zero-loop snap!
    If (Not IsFXOn()) Or (wsCalc Is Nothing) Then
        SnapAllDisplayToTargets wsDash
        Application.Calculation = XL_CALC_AUTO
        Application.EnableEvents = True
        Exit Sub
    End If

    ' Step 2: Read CURRENT mid-flight display values (Start) & evaluated targets (Target)
    Dim sPct As Double, tPct As Double
    Dim sWords As Double, tWords As Double
    Dim sMo As Double, tMo As Double
    Dim sCum As Double, tCum As Double, prevCum As Double
    Dim sNew As Double, tNew As Double, sRev As Double, tRev As Double, sMas As Double, tMas As Double
    Dim sCumM As Double, tCumM As Double, sCumL As Double, tCumL As Double
    Dim sWkN(1 To 5) As Double, tWkN(1 To 5) As Double
    Dim sWkP(1 To 5) As Double, tWkP(1 To 5) As Double
    Dim sWkM(1 To 5, 1 To 3) As Double, tWkM(1 To 5, 1 To 3) As Double

    Dim tv As Variant, wkE As Variant, wkH As Variant, wkAQ As Variant
    Dim cH As Variant, cI As Variant, cM As Variant
    Dim i As Long, j As Long

    tv = wsCalc.Range("V2:V10").Value2
    tPct = SafeDbl(tv(1, 1), 0#): If tPct < 0# Then tPct = 0#: If tPct > 1# Then tPct = 1#
    tWords = SafeDbl(tv(2, 1), CDbl(doneCnt))
    tMo = SafeDbl(tv(3, 1), 0#): If tMo < 0# Then tMo = 0#: If tMo > 1# Then tMo = 1#
    prevCum = SafeDbl(tv(4, 1), 0#)
    tCum = prevCum + tWords
    tNew = SafeDbl(tv(5, 1), 0#)
    tRev = SafeDbl(tv(6, 1), 0#)
    tMas = SafeDbl(tv(7, 1), 0#)
    tCumM = SafeDbl(tv(8, 1), 0#)
    tCumL = SafeDbl(tv(9, 1), 0#)

    sPct = SafeDbl(wsCalc.Range("B2").Value2, tPct)
    sWords = SafeDbl(wsCalc.Range("F31").Value2, tWords)
    sMo = SafeDbl(wsCalc.Range("D2").Value2, tMo)
    sCum = SafeDbl(wsCalc.Range("G31").Value2, tCum)
    sNew = SafeDbl(wsCalc.Range("J2").Value2, tNew)
    sRev = SafeDbl(wsCalc.Range("J3").Value2, tRev)
    sMas = SafeDbl(wsCalc.Range("J4").Value2, tMas)
    sCumM = SafeDbl(wsCalc.Range("K31").Value2, tCumM)
    sCumL = SafeDbl(wsCalc.Range("L31").Value2, tCumL)

    wkE = wsSt.Range("E13:E17").Value2
    wkH = wsSt.Range("H13:H17").Value2
    wkAQ = wsSt.Range("AQ13:AS17").Value2
    cH = wsCalc.Range("H2:H6").Value2
    cI = wsCalc.Range("I2:I6").Value2
    cM = wsCalc.Range("M2:O6").Value2

    For i = 1 To 5
        tWkN(i) = SafeDbl(wkE(i, 1), 0#)
        sWkN(i) = SafeDbl(cH(i, 1), tWkN(i))
        tWkP(i) = SafeDbl(wkH(i, 1), 0#)
        sWkP(i) = SafeDbl(cI(i, 1), tWkP(i))
        For j = 1 To 3
            tWkM(i, j) = SafeDbl(wkAQ(i, j), 0#)
            sWkM(i, j) = SafeDbl(cM(i, j), tWkM(i, j))
        Next j
    Next i

    ' Detect 100% transition for celebration double-hop + soft halo fade-in!
    Dim curDtKey As Long, isCelebrateNow As Boolean
    curDtKey = 0
    If IsDate(wsDash.Range("G8").Value) Then curDtKey = CLng(CDate(wsDash.Range("G8").Value))
    isCelebrateNow = forceCelebrate Or ((doneCnt >= targetCnt) And (prevDone >= 0 And prevDone < targetCnt) And (curDtKey <> gLastCelebratedDate))
    If isCelebrateNow And (Not forceCelebrate) Then gLastCelebratedDate = curDtKey

    ' Pet stage shapes & base coordinates
    Dim bL As Single, bT As Single, bW As Single, bH As Single
    ReadPetBaseRect wsDash, wsCalc, bL, bT, bW, bH

    Dim oldShp As Shape, newShp As Shape, halo As Shape
    Dim stageChanged As Boolean
    stageChanged = (newStage <> oldStage)

    On Error Resume Next
    Set oldShp = wsDash.Shapes("PetStage_" & CStr(oldStage))
    Set newShp = wsDash.Shapes("PetStage_" & CStr(newStage))
    Set halo = wsDash.Shapes("FX_PET_HALO")

    ' Prepare shapes cleanly before entering frame loop
    Dim k As Long, anyShp As Shape
    For k = 0 To 5
        If k <> oldStage And k <> newStage Then
            Set anyShp = wsDash.Shapes("PetStage_" & CStr(k))
            If Not anyShp Is Nothing Then anyShp.Visible = MSO_FALSE
        End If
    Next k

    If stageChanged Then
        If Not oldShp Is Nothing Then
            oldShp.Visible = MSO_TRUE
            oldShp.Fill.Transparency = 0!
        End If
        If Not newShp Is Nothing Then
            newShp.Fill.Transparency = 1!
            newShp.Visible = MSO_TRUE
        End If
    Else
        If Not newShp Is Nothing Then
            newShp.Fill.Transparency = 0!
            newShp.Visible = MSO_TRUE
        End If
    End If

    If Not halo Is Nothing Then
        If isCelebrateNow Then
            halo.Line.Transparency = 1!
            halo.Visible = MSO_TRUE
        ElseIf doneCnt < targetCnt And (Not forceCelebrate) Then
            halo.Visible = MSO_FALSE
        End If
    End If
    On Error GoTo Cleanup

    ' Step 3: Enter Manual calc mode + Events off (ScreenUpdating STAYS ON so Excel renders every frame!)
    Application.Calculation = XL_CALC_MANUAL
    Application.EnableEvents = False
    Application.ScreenUpdating = True

    Dim durMs As Double, tStart As Double, frameTargetMs As Double
    Dim f As Long, rawT As Double, e As Double
    Dim curPct As Double, curMo As Double, curW As Double
    Dim sc As Single, dy As Single, curWShp As Single, curHShp As Single
    Dim outH(1 To 5, 1 To 1) As Variant
    Dim outI(1 To 5, 1 To 1) As Variant
    Dim outM(1 To 5, 1 To 3) As Variant

    durMs = IIf(isCelebrateNow, ANIM_CELEB_MS, ANIM_DURATION_MS)
    tStart = NowMs()

    For f = 1 To ANIM_FRAMES
        ' Immediate preemptive cancellation if user clicked again!
        If gAnimToken <> myToken Then Exit Sub

        rawT = CDbl(f) / CDbl(ANIM_FRAMES)
        e = EaseOutCubic(rawT)

        ' A) Tween all _Calc chart display buffers in lockstep
        curPct = sPct + (tPct - sPct) * e
        If curPct < 0# Then curPct = 0#
        If curPct > 1# Then curPct = 1#
        curMo = sMo + (tMo - sMo) * e
        If curMo < 0# Then curMo = 0#
        If curMo > 1# Then curMo = 1#
        curW = sWords + (tWords - sWords) * e

        wsCalc.Range("B2").Value = curPct
        wsCalc.Range("B3").Value = 1# - curPct
        wsCalc.Range("B5").Value = curPct
        wsCalc.Range("B6").Value = 1# - curPct
        wsCalc.Range("D2").Value = curMo
        wsCalc.Range("D3").Value = 1# - curMo
        wsCalc.Range("F31").Value = curW
        wsCalc.Range("G31").Value = sCum + (tCum - sCum) * e
        wsCalc.Range("J2").Value = sNew + (tNew - sNew) * e
        wsCalc.Range("J3").Value = sRev + (tRev - sRev) * e
        wsCalc.Range("J4").Value = sMas + (tMas - sMas) * e
        wsCalc.Range("K31").Value = sCumM + (tCumM - sCumM) * e
        wsCalc.Range("L31").Value = sCumL + (tCumL - sCumL) * e

        For i = 1 To 5
            outH(i, 1) = sWkN(i) + (tWkN(i) - sWkN(i)) * e
            outI(i, 1) = sWkP(i) + (tWkP(i) - sWkP(i)) * e
            For j = 1 To 3
                outM(i, j) = sWkM(i, j) + (tWkM(i, j) - sWkM(i, j)) * e
            Next j
        Next i
        wsCalc.Range("H2:H6").Value = outH
        wsCalc.Range("I2:I6").Value = outI
        wsCalc.Range("M2:O6").Value = outM

        ' B) Tween Pet Companion (Cross-Fade + Elastic Pop-Bounce OR Same-Stage Micro-Hop OR 100% Double-Hop!)
        On Error Resume Next
        If bW > 10! And bH > 10! And Not newShp Is Nothing Then
            If stageChanged Then
                ' Cross-fade transparency 1.0 -> 0.0 (new) & 0.0 -> 1.0 (old)
                newShp.Fill.Transparency = CSng(1# - e)
                If Not oldShp Is Nothing Then oldShp.Fill.Transparency = CSng(e)

                If isCelebrateNow Then
                    ' 100% Celebration: gentle 2-beat joyful double-hop!
                    Dim hop2 As Double
                    hop2 = Abs(Sin(2# * PI_VAL * rawT))
                    sc = CSng(0.92# + 0.08# * e + 0.045# * hop2)
                    dy = CSng(-4.5# * hop2)
                Else
                    ' Elastic Pop-Bounce: 0.90x -> 1.04x -> 1.00x + 3pt lift
                    If rawT < 0.65# Then
                        sc = CSng(0.9# + 0.14# * (rawT / 0.65#))
                    Else
                        sc = CSng(1.04# - 0.04# * ((rawT - 0.65#) / 0.35#))
                    End If
                    dy = CSng(-3# * Sin(PI_VAL * rawT))
                End If
            ElseIf isCelebrateNow Then
                Dim hopS As Double
                hopS = Abs(Sin(2# * PI_VAL * rawT))
                sc = CSng(1# + 0.045# * hopS)
                dy = CSng(-4.5# * hopS)
            Else
                ' Same stage check-off: cheerful micro-hop 1.00x -> 1.035x -> 1.00x + 2pt lift
                sc = CSng(1# + 0.035# * Sin(PI_VAL * rawT))
                dy = CSng(-2# * Sin(PI_VAL * rawT))
            End If

            curWShp = bW * sc
            curHShp = bH * sc
            newShp.Width = curWShp
            newShp.Height = curHShp
            newShp.Left = bL + (bW - curWShp) / 2!
            newShp.Top = bT + (bH - curHShp) / 2! + dy
        End If

        If isCelebrateNow And Not halo Is Nothing Then
            halo.Line.Transparency = CSng(1# - e)
        End If
        On Error GoTo Cleanup

        ' Yield so Excel paints smoothly & processes rapid clicks immediately
        DoEvents
        If gAnimToken <> myToken Then Exit Sub

        ' Frame pacing (~18ms/frame) without blocking Sleep or Application.Wait
        frameTargetMs = tStart + (CDbl(f) * (durMs / CDbl(ANIM_FRAMES)))
        Do While NowMs() < frameTargetMs
            DoEvents
            If gAnimToken <> myToken Then Exit Sub
        Loop
    Next f

Cleanup:
    ' Only the winning (non-interrupted) tween finalizes targets and restores Automatic calc!
    If gAnimToken = myToken Then
        SnapAllDisplayToTargets wsDash
        If forceCelebrate And Not halo Is Nothing Then
            On Error Resume Next
            halo.Line.Transparency = 0!
            halo.Visible = IIf(doneCnt >= targetCnt, MSO_TRUE, MSO_FALSE)
            On Error GoTo 0
        End If
        Application.Calculation = XL_CALC_AUTO
        Application.EnableEvents = True
    End If
End Sub

' =============================================================================
' WORKBOOK INIT & AUTOSAVE
' =============================================================================
Public Sub InitTrackerWorkbook()
    On Error Resume Next
    If Application.Calculation <> XL_CALC_AUTO Then Application.Calculation = XL_CALC_AUTO
    Dim wsH As Worksheet, wsC As Worksheet, wsDash As Worksheet
    Set wsH = GetHistory()
    If Not wsH Is Nothing Then
        If wsH.Visible <> XL_SHEET_VERY_HIDDEN Then wsH.Visible = XL_SHEET_VERY_HIDDEN
    End If
    Set wsC = GetCalc()
    If Not wsC Is Nothing Then
        If wsC.Visible <> XL_SHEET_VERY_HIDDEN Then wsC.Visible = XL_SHEET_VERY_HIDDEN
    End If
    gCurrentStage = -1
    gAnimToken = gAnimToken + 1
    Set wsDash = GetDash()
    CleanupAllFX
    SyncAllCheckShapes wsDash
    SnapAllDisplayToTargets wsDash
    SyncFXButtonStyle
    SyncFlashcardButtons
    On Error GoTo 0
End Sub

Public Sub AutoSaveBeforeWorkbookSave()
    On Error Resume Next
    If gBusy Then Exit Sub
    SaveHistorySnapshotOnly GetDash()
    On Error GoTo 0
End Sub

' =============================================================================
' UNDO CAPTURE & RESTORE
' =============================================================================
Private Sub CaptureUndo(ByVal wsDash As Worksheet)
    Dim i As Long
    On Error Resume Next
    If IsDate(wsDash.Range("G8").Value) Then gUndoDate = CDate(wsDash.Range("G8").Value) Else gUndoDate = Date
    gUndoTarget = GetDailyTarget(wsDash)
    For i = 1 To 10
        gUndoChecks(i) = IsCheckedVal(wsDash.Cells(15 + i, 6).Value2)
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
    Dim wsDash As Worksheet, i As Long, myToken As Long
    Set wsDash = GetDash()

    gAnimToken = gAnimToken + 1
    myToken = gAnimToken
    gBusy = True
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = XL_CALC_MANUAL
    On Error GoTo Cleanup

    wsDash.Range("G8").Value = gUndoDate
    wsDash.Range("J8").Value = gUndoTarget
    For i = 1 To 10
        wsDash.Cells(15 + i, 6).Value = gUndoChecks(i)
        wsDash.Cells(15 + i, 7).Value = gUndoWords(i)
        wsDash.Cells(15 + i, 9).Value = gUndoPhons(i)
        wsDash.Cells(15 + i, 11).Value = gUndoMeans(i)
        SyncOneCheckShape wsDash, "CHK_DAY_" & CStr(i), gUndoChecks(i)
    Next i
    SaveCurrentDayToHistory wsDash
    Application.Calculation = XL_CALC_AUTO
    Application.ScreenUpdating = True
    gBusy = False

    RunUnifiedTween myToken, -1, False
    ShowToast wsDash, GetMsg(15)
    Exit Sub

Cleanup:
    Application.Calculation = XL_CALC_AUTO
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    gBusy = False
End Sub

' =============================================================================
' AUTO-PROMOTE PIPELINE: Moi hoc -> Dang on (max 10 words when 0 Dang on left!)
' =============================================================================
Public Function AutoPromoteNewWords() As Long
    Dim wsVoc As Worksheet, lastVoc As Long, r As Long
    Dim lblRev As String, lblNew As String, promoted As Long
    Dim arr As Variant

    Set wsVoc = GetVocab()
    lblRev = GetMsg(27)
    lblNew = GetMsg(25)
    lastVoc = wsVoc.Cells(wsVoc.Rows.Count, 3).End(xlUp).Row
    If lastVoc < 8 Then Exit Function

    arr = wsVoc.Range("C8:J" & CStr(lastVoc)).Value2
    For r = 1 To UBound(arr, 1)
        If Len(Trim$(CStr(arr(r, 1)))) > 0 Then
            If StrComp(Trim$(CStr(arr(r, 8))), lblRev, vbTextCompare) = 0 Then
                AutoPromoteNewWords = 0
                Exit Function
            End If
        End If
    Next r

    promoted = 0
    For r = 1 To UBound(arr, 1)
        If Len(Trim$(CStr(arr(r, 1)))) > 0 Then
            If StrComp(Trim$(CStr(arr(r, 8))), lblNew, vbTextCompare) = 0 Then
                wsVoc.Cells(7 + r, 10).Value = lblRev
                promoted = promoted + 1
                If promoted >= 10 Then Exit For
            End If
        End If
    Next r
    AutoPromoteNewWords = promoted
End Function

' =============================================================================
' INTERNAL SAVE & LOAD ENGINE (_History xlSheetVeryHidden + Kho Tu Vung 2-Way!)
' =============================================================================
Private Function FindHistoryRow(ByVal wsH As Worksheet, ByVal dtKey As String) As Long
    Dim lastR As Long, r As Long
    lastR = wsH.Cells(wsH.Rows.Count, 1).End(xlUp).Row
    If lastR < 2 Then Exit Function
    For r = 2 To lastR
        If StrComp(Trim$(CStr(wsH.Cells(r, 1).Value2)), dtKey, vbTextCompare) = 0 Then
            FindHistoryRow = r
            Exit Function
        End If
    Next r
End Function

Private Sub SaveHistorySnapshotOnly(ByVal wsDash As Worksheet)
    Dim wsH As Worksheet, curDt As Date, dtKey As String
    Dim targetCnt As Long, doneCnt As Long, rowIdx As Long, i As Long
    Dim buf(1 To 1, 1 To 44) As Variant

    If IsDate(wsDash.Range("G8").Value) Then curDt = CDate(wsDash.Range("G8").Value) Else curDt = Date
    dtKey = Format$(curDt, "yyyy-mm-dd")
    targetCnt = GetDailyTarget(wsDash)
    doneCnt = GetDoneCount(wsDash)

    Set wsH = GetHistory()
    If wsH Is Nothing Then Exit Sub

    rowIdx = FindHistoryRow(wsH, dtKey)
    If rowIdx = 0 Then
        rowIdx = wsH.Cells(wsH.Rows.Count, 1).End(xlUp).Row + 1
        If rowIdx < 2 Then rowIdx = 2
    End If
    buf(1, 1) = dtKey
    buf(1, 2) = targetCnt
    buf(1, 3) = doneCnt
    buf(1, 4) = IIf(targetCnt > 0, CDbl(doneCnt) / CDbl(targetCnt), 0#)
    For i = 1 To 10
        buf(1, 4 + (i - 1) * 4 + 1) = IsCheckedVal(wsDash.Cells(15 + i, 6).Value2)
        buf(1, 4 + (i - 1) * 4 + 2) = CStr(wsDash.Cells(15 + i, 7).Value2)
        buf(1, 4 + (i - 1) * 4 + 3) = CStr(wsDash.Cells(15 + i, 9).Value2)
        buf(1, 4 + (i - 1) * 4 + 4) = CStr(wsDash.Cells(15 + i, 11).Value2)
    Next i
    wsH.Range(wsH.Cells(rowIdx, 1), wsH.Cells(rowIdx, 44)).Value = buf
End Sub

Private Sub SyncOneDashRowToVocab(ByVal wsDash As Worksheet, ByVal rowNum As Long, ByVal curDt As Date, ByVal incReviewOnCheck As Boolean)
    Dim wsVoc As Worksheet, wTxt As String, pTxt As String, mTxt As String
    Dim isDone As Boolean, foundRow As Long, lastVoc As Long
    Dim lblMaster As String, lblRev As String

    wTxt = Trim$(CStr(wsDash.Cells(rowNum, 7).Value2))
    If Len(wTxt) = 0 Then Exit Sub

    Set wsVoc = GetVocab()
    lblMaster = GetMsg(24)
    lblRev = GetMsg(27)
    isDone = IsCheckedVal(wsDash.Cells(rowNum, 6).Value2)

    foundRow = FindVocabRow(wsVoc, wTxt)
    If foundRow > 0 Then
        Dim prevLvl As String
        prevLvl = Trim$(CStr(wsVoc.Cells(foundRow, 10).Value2))
        If isDone Then
            If StrComp(prevLvl, lblMaster, vbTextCompare) <> 0 Then wsVoc.Cells(foundRow, 10).Value = lblMaster
            If incReviewOnCheck And StrComp(prevLvl, lblMaster, vbTextCompare) <> 0 Then
                wsVoc.Cells(foundRow, 11).Value = CLng(Val(wsVoc.Cells(foundRow, 11).Value2)) + 1
            ElseIf CLng(Val(wsVoc.Cells(foundRow, 11).Value2)) < 1 Then
                wsVoc.Cells(foundRow, 11).Value = 1
            End If
            wsVoc.Cells(foundRow, 15).Value = curDt
        Else
            If StrComp(prevLvl, lblRev, vbTextCompare) <> 0 Then wsVoc.Cells(foundRow, 10).Value = lblRev
        End If
    Else
        pTxt = Trim$(CStr(wsDash.Cells(rowNum, 9).Value2))
        mTxt = Trim$(CStr(wsDash.Cells(rowNum, 11).Value2))
        lastVoc = wsVoc.Cells(wsVoc.Rows.Count, 3).End(xlUp).Row
        If lastVoc < 8 Then lastVoc = 7
        If lastVoc < 250 Then
            lastVoc = lastVoc + 1
            wsVoc.Cells(lastVoc, 3).Value = wTxt
            wsVoc.Cells(lastVoc, 4).Value = pTxt
            wsVoc.Cells(lastVoc, 5).Value = wsVoc.Cells(8, 5).Value2
            wsVoc.Cells(lastVoc, 6).Value = mTxt
            wsVoc.Cells(lastVoc, 8).Value = wsVoc.Cells(8, 8).Value2
            wsVoc.Cells(lastVoc, 9).Value = curDt
            wsVoc.Cells(lastVoc, 10).Value = IIf(isDone, lblMaster, lblRev)
            wsVoc.Cells(lastVoc, 11).Value = IIf(isDone, 1, 0)
            If isDone Then wsVoc.Cells(lastVoc, 15).Value = curDt
        End If
    End If
End Sub

Public Sub SaveCurrentDayToHistory(ByVal wsDash As Worksheet)
    Dim curDt As Date, i As Long
    If IsDate(wsDash.Range("G8").Value) Then curDt = CDate(wsDash.Range("G8").Value) Else curDt = Date
    SaveHistorySnapshotOnly wsDash
    For i = 1 To 10
        SyncOneDashRowToVocab wsDash, 15 + i, curDt, False
    Next i
End Sub

Public Sub LoadDayFromHistory(ByVal wsDash As Worksheet, ByVal targetDt As Date)
    Dim wsH As Worksheet, wsVoc As Worksheet, dtKey As String
    Dim rowIdx As Long, i As Long, buf As Variant
    Dim lastVoc As Long, r As Long, slot As Long, lblMaster As String, isMastered As Boolean

    dtKey = Format$(targetDt, "yyyy-mm-dd")
    Set wsH = GetHistory()
    rowIdx = 0
    If Not wsH Is Nothing Then rowIdx = FindHistoryRow(wsH, dtKey)

    If rowIdx > 0 Then
        buf = wsH.Range(wsH.Cells(rowIdx, 1), wsH.Cells(rowIdx, 44)).Value
        If IsNumeric(buf(1, 2)) Then
            Dim tVal As Long
            tVal = CLng(buf(1, 2))
            If tVal >= 6 And tVal <= 10 Then wsDash.Range("J8").Value = tVal
        End If
        For i = 1 To 10
            Dim ckVal As Boolean
            ckVal = IsCheckedVal(buf(1, 4 + (i - 1) * 4 + 1))
            wsDash.Cells(15 + i, 6).Value = ckVal
            wsDash.Cells(15 + i, 7).Value = CStr(buf(1, 4 + (i - 1) * 4 + 2))
            wsDash.Cells(15 + i, 9).Value = CStr(buf(1, 4 + (i - 1) * 4 + 3))
            wsDash.Cells(15 + i, 11).Value = CStr(buf(1, 4 + (i - 1) * 4 + 4))
            SyncOneCheckShape wsDash, "CHK_DAY_" & CStr(i), ckVal
        Next i
        Exit Sub
    End If

    Set wsVoc = GetVocab()
    lblMaster = GetMsg(24)
    lastVoc = wsVoc.Cells(wsVoc.Rows.Count, 3).End(xlUp).Row
    If lastVoc < 8 Then lastVoc = 8

    slot = 0
    For r = 8 To lastVoc
        If Len(Trim$(CStr(wsVoc.Cells(r, 3).Value2))) > 0 And IsDate(wsVoc.Cells(r, 9).Value) Then
            If CLng(CDate(wsVoc.Cells(r, 9).Value)) = CLng(targetDt) Then
                slot = slot + 1
                If slot > 10 Then Exit For
                isMastered = (StrComp(Trim$(CStr(wsVoc.Cells(r, 10).Value2)), lblMaster, vbTextCompare) = 0)
                wsDash.Cells(15 + slot, 6).Value = isMastered
                wsDash.Cells(15 + slot, 7).Value = wsVoc.Cells(r, 3).Value2
                wsDash.Cells(15 + slot, 9).Value = wsVoc.Cells(r, 4).Value2
                wsDash.Cells(15 + slot, 11).Value = wsVoc.Cells(r, 6).Value2
                SyncOneCheckShape wsDash, "CHK_DAY_" & CStr(slot), isMastered
            End If
        End If
    Next r

    Do While slot < 10
        slot = slot + 1
        wsDash.Cells(15 + slot, 6).Value = False
        wsDash.Cells(15 + slot, 7).Value = ""
        wsDash.Cells(15 + slot, 9).Value = ""
        wsDash.Cells(15 + slot, 11).Value = ""
        SyncOneCheckShape wsDash, "CHK_DAY_" & CStr(slot), False
    Loop
End Sub

' =============================================================================
' FISHER-YATES DICE ROLL BUTTON (`BtnRollDice`) -- REPEATABLE RANDOM FILL!
' =============================================================================
Private Sub FisherYatesShuffle(ByRef arr() As Long, ByVal n As Long)
    Dim i As Long, j As Long, tmp As Long
    If n <= 1 Then Exit Sub
    For i = n To 2 Step -1
        j = Int(Rnd() * i) + 1
        tmp = arr(i): arr(i) = arr(j): arr(j) = tmp
    Next i
End Sub

Private Function IsInKeyList(ByVal candidate As String, ByRef keys() As String, ByVal kCount As Long) As Boolean
    Dim i As Long
    For i = 1 To kCount
        If StrComp(candidate, keys(i), vbTextCompare) = 0 Then
            IsInKeyList = True
            Exit Function
        End If
    Next i
End Function

Public Sub BtnRollDice()
    Dim wsDash As Worksheet, wsVoc As Worksheet
    Dim r As Long, i As Long, lastVoc As Long, myToken As Long
    Dim doneCnt As Long, targetCnt As Long, isPartial As Boolean
    Dim keepWords(1 To 10) As String, keepCnt As Long
    Dim targetRows(1 To 10) As Long, needCnt As Long
    Dim prevFirstWord As String
    Dim lblRev As String, lblNew As String, lblMaster As String
    Dim poolA() As Long, nA As Long, poolB() As Long, nB As Long, poolC() As Long, nC As Long
    Dim chosen(1 To 10) As Long, cCnt As Long, wTxt As String, lvl As String, idx As Long

    Set wsDash = GetDash()
    Set wsVoc = GetVocab()

    gAnimToken = gAnimToken + 1
    myToken = gAnimToken
    gDiceSpin = gDiceSpin + 1
    Randomize Timer + CDbl(gDiceSpin) * 13.37#

    CaptureUndo wsDash
    prevFirstWord = Trim$(CStr(wsDash.Cells(16, 7).Value2))

    gBusy = True
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = XL_CALC_MANUAL
    On Error GoTo Cleanup

    doneCnt = GetDoneCount(wsDash)
    targetCnt = GetDailyTarget(wsDash)
    isPartial = (doneCnt > 0 And doneCnt < targetCnt)

    keepCnt = 0: needCnt = 0
    For r = 16 To 25
        wTxt = Trim$(CStr(wsDash.Cells(r, 7).Value2))
        If isPartial And Len(wTxt) > 0 And IsCheckedVal(wsDash.Cells(r, 6).Value2) Then
            keepCnt = keepCnt + 1: keepWords(keepCnt) = wTxt
        Else
            needCnt = needCnt + 1: targetRows(needCnt) = r
        End If
    Next r

    lblMaster = GetMsg(24): lblNew = GetMsg(25): lblRev = GetMsg(27)
    lastVoc = wsVoc.Cells(wsVoc.Rows.Count, 3).End(xlUp).Row
    If lastVoc < 8 Then lastVoc = 8

    ReDim poolA(1 To lastVoc): ReDim poolB(1 To lastVoc): ReDim poolC(1 To lastVoc)
    nA = 0: nB = 0: nC = 0

    For r = 8 To lastVoc
        wTxt = Trim$(CStr(wsVoc.Cells(r, 3).Value2))
        If Len(wTxt) > 0 Then
            If Not IsInKeyList(wTxt, keepWords, keepCnt) Then
                lvl = Trim$(CStr(wsVoc.Cells(r, 10).Value2))
                If StrComp(lvl, lblRev, vbTextCompare) = 0 Then
                    nA = nA + 1: poolA(nA) = r
                ElseIf StrComp(lvl, lblNew, vbTextCompare) = 0 Then
                    nB = nB + 1: poolB(nB) = r
                Else
                    nC = nC + 1: poolC(nC) = r
                End If
            End If
        End If
    Next r

    FisherYatesShuffle poolA, nA
    FisherYatesShuffle poolB, nB
    FisherYatesShuffle poolC, nC

    cCnt = 0
    For i = 1 To nA
        If cCnt >= needCnt Then Exit For
        cCnt = cCnt + 1: chosen(cCnt) = poolA(i)
    Next i
    For i = 1 To nB
        If cCnt >= needCnt Then Exit For
        cCnt = cCnt + 1: chosen(cCnt) = poolB(i)
    Next i
    For i = 1 To nC
        If cCnt >= needCnt Then Exit For
        cCnt = cCnt + 1: chosen(cCnt) = poolC(i)
    Next i

    If (Not isPartial) And cCnt >= 2 Then
        If StrComp(Trim$(CStr(wsVoc.Cells(chosen(1), 3).Value2)), prevFirstWord, vbTextCompare) = 0 Then
            idx = chosen(1): chosen(1) = chosen(2): chosen(2) = idx
        End If
    End If

    For i = 1 To needCnt
        r = targetRows(i)
        wsDash.Cells(r, 6).Value = False
        SyncOneCheckShape wsDash, "CHK_DAY_" & CStr(r - 15), False
        If i <= cCnt Then
            idx = chosen(i)
            wsDash.Cells(r, 7).Value = wsVoc.Cells(idx, 3).Value2
            wsDash.Cells(r, 9).Value = wsVoc.Cells(idx, 4).Value2
            wsDash.Cells(r, 11).Value = wsVoc.Cells(idx, 6).Value2
        Else
            wsDash.Cells(r, 7).Value = "": wsDash.Cells(r, 9).Value = "": wsDash.Cells(r, 11).Value = ""
        End If
    Next i

    gLastCelebratedDate = 0
    SaveHistorySnapshotOnly wsDash
    Application.Calculation = XL_CALC_AUTO
    Application.ScreenUpdating = True
    gBusy = False

    RunUnifiedTween myToken, -1, False
    If isPartial Then ShowToast wsDash, GetMsg(33) Else ShowToast wsDash, GetMsg(32)
    Exit Sub

Cleanup:
    Application.Calculation = XL_CALC_AUTO
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    gBusy = False
End Sub

' =============================================================================
' 1-CLICK SRS QUICK REVIEW (`B30:B35` / CHK_SRS_1..6) & MUC ON DROPDOWN (`Q30:S35`)
' =============================================================================
Private Sub CompleteSRSRow(ByVal wsDash As Worksheet, ByVal rowNum As Long, ByVal forcedLevel As String, ByRef promotedOut As Long)
    Dim wsVoc As Worksheet, wTxt As String, curDt As Date
    Dim foundRow As Long, curLvl As String, newLvl As String, revCnt As Long
    Dim lblMaster As String, lblRev As String, lblNew As String
    Dim shVocName As String, rankN As Long

    promotedOut = 0
    wTxt = Trim$(CStr(wsDash.Cells(rowNum, 3).Value2))
    If Len(wTxt) = 0 Then
        wsDash.Cells(rowNum, 2).Value = False
        SyncOneCheckShape wsDash, "CHK_SRS_" & CStr(rowNum - 29), False
        Exit Sub
    End If

    If IsDate(wsDash.Range("G8").Value) Then curDt = CDate(wsDash.Range("G8").Value) Else curDt = Date
    Set wsVoc = GetVocab()
    lblMaster = GetMsg(24): lblNew = GetMsg(25): lblRev = GetMsg(27)

    foundRow = FindVocabRow(wsVoc, wTxt)
    If foundRow > 0 Then
        revCnt = CLng(Val(wsVoc.Cells(foundRow, 11).Value2)) + 1
        curLvl = Trim$(CStr(wsVoc.Cells(foundRow, 10).Value2))
        If Len(forcedLevel) > 0 Then
            newLvl = forcedLevel
        ElseIf StrComp(curLvl, lblNew, vbTextCompare) = 0 Then
            newLvl = lblRev
        ElseIf revCnt >= 3 Then
            newLvl = lblMaster
        Else
            newLvl = lblRev
        End If
        wsVoc.Cells(foundRow, 10).Value = newLvl
        wsVoc.Cells(foundRow, 11).Value = revCnt
        wsVoc.Cells(foundRow, 15).Value = curDt
        If StrComp(newLvl, lblMaster, vbTextCompare) = 0 Then promotedOut = AutoPromoteNewWords()
    End If

    wsDash.Cells(rowNum, 2).Value = False
    SyncOneCheckShape wsDash, "CHK_SRS_" & CStr(rowNum - 29), False
    If Len(forcedLevel) > 0 Then
        shVocName = GetMsg(31)
        rankN = rowNum - 29
        wsDash.Cells(rowNum, 17).Formula = "=IFERROR(INDEX('" & shVocName & "'!$J$8:$J$250,MATCH(" & CStr(rankN) & ",'" & shVocName & "'!$N$8:$N$250,0)),"""")"
    End If
End Sub

' =============================================================================
' ULTRA-SMOOTH 1-CLICK CHECKBOX SHAPE HANDLER (`ToggleVocabCheck`)
'   - Instant preemptive `gAnimToken` cancel on rapid clicks!
'   - Runs Unified Ease-Out Cubic Tween for ALL Charts + Pet Cross-Fade/Bounce!
' =============================================================================
Public Sub ToggleVocabCheck()
    On Error GoTo Cleanup
    If gBusy Then Exit Sub

    Dim callerName As String, wsDash As Worksheet
    Dim idx As Long, rowNum As Long, myToken As Long
    Dim prevDone As Long, newVal As Boolean
    Dim curDt As Date, promo As Long

    callerName = CStr(Application.Caller)
    If Len(callerName) = 0 Then Exit Sub
    Set wsDash = GetDash()

    gAnimToken = gAnimToken + 1
    myToken = gAnimToken

    gBusy = True
    Application.EnableEvents = False

    If IsDate(wsDash.Range("G8").Value) Then curDt = CDate(wsDash.Range("G8").Value) Else curDt = Date

    If Left$(callerName, 8) = "CHK_DAY_" Then
        idx = CLng(Val(Mid$(callerName, 9)))
        If idx < 1 Or idx > 10 Then GoTo Cleanup
        rowNum = 15 + idx

        CaptureUndo wsDash
        prevDone = GetDoneCount(wsDash)
        newVal = Not IsCheckedVal(wsDash.Cells(rowNum, 6).Value2)
        wsDash.Cells(rowNum, 6).Value = newVal
        SyncOneCheckShape wsDash, callerName, newVal
        If Not newVal Then gLastCelebratedDate = 0

        SyncOneDashRowToVocab wsDash, rowNum, curDt, newVal
        promo = 0
        If newVal Then promo = AutoPromoteNewWords()

        ' Release gBusy BEFORE entering tween so rapid clicks preempt smoothly!
        gBusy = False
        RunUnifiedTween myToken, prevDone, False
        If promo > 0 And gAnimToken = myToken Then ShowToast wsDash, GetMsg(34) & " " & CStr(promo) & " " & GetMsg(35)
        Exit Sub

    ElseIf Left$(callerName, 8) = "CHK_SRS_" Then
        idx = CLng(Val(Mid$(callerName, 9)))
        If idx < 1 Or idx > 6 Then GoTo Cleanup
        rowNum = 29 + idx
        CompleteSRSRow wsDash, rowNum, "", promo
        gBusy = False
        RunUnifiedTween myToken, -1, False
        If gAnimToken = myToken Then
            If promo > 0 Then ShowToast wsDash, GetMsg(34) & " " & CStr(promo) & " " & GetMsg(35) Else ShowToast wsDash, GetMsg(29)
        End If
        Exit Sub
    End If

Cleanup:
    Application.Calculation = XL_CALC_AUTO
    Application.EnableEvents = True
    gBusy = False
End Sub

Public Sub ToggleVocabRowDirect(ByVal rowNum As Long)
    On Error GoTo Cleanup
    If gBusy Then Exit Sub
    If rowNum < 16 Or rowNum > 25 Then Exit Sub

    Dim wsDash As Worksheet, myToken As Long
    Dim prevDone As Long, newVal As Boolean, curDt As Date, promo As Long
    Set wsDash = GetDash()

    gAnimToken = gAnimToken + 1
    myToken = gAnimToken
    gBusy = True
    Application.EnableEvents = False

    If IsDate(wsDash.Range("G8").Value) Then curDt = CDate(wsDash.Range("G8").Value) Else curDt = Date
    CaptureUndo wsDash
    prevDone = GetDoneCount(wsDash)
    newVal = Not IsCheckedVal(wsDash.Cells(rowNum, 6).Value2)
    wsDash.Cells(rowNum, 6).Value = newVal
    SyncOneCheckShape wsDash, "CHK_DAY_" & CStr(rowNum - 15), newVal
    If Not newVal Then gLastCelebratedDate = 0
    SyncOneDashRowToVocab wsDash, rowNum, curDt, newVal
    promo = 0
    If newVal Then promo = AutoPromoteNewWords()

    gBusy = False
    RunUnifiedTween myToken, prevDone, False
    If promo > 0 And gAnimToken = myToken Then ShowToast wsDash, GetMsg(34) & " " & CStr(promo) & " " & GetMsg(35)
    Exit Sub

Cleanup:
    Application.Calculation = XL_CALC_AUTO
    Application.EnableEvents = True
    gBusy = False
End Sub

Public Sub OnDashCheckBoxClick()
    ToggleVocabCheck
End Sub

Public Sub HandleDashSelectionClick(ByVal wsDash As Worksheet, ByVal Target As Range)
    If gBusy Then Exit Sub
    If Target.CountLarge > 1 Then Exit Sub
    If Intersect(Target, wsDash.Range("F16:F25,B30:B35")) Is Nothing Then Exit Sub
    HandleLegacyToggleCell wsDash, Target
End Sub

Public Sub HandleDashDoubleClick(ByVal wsDash As Worksheet, ByVal Target As Range, ByRef Cancel As Boolean)
    If gBusy Then Exit Sub
    If Target.CountLarge > 1 Then Exit Sub
    If Intersect(Target, wsDash.Range("F16:F25,B30:B35")) Is Nothing Then Exit Sub
    Cancel = True
    HandleLegacyToggleCell wsDash, Target
End Sub

Private Sub HandleLegacyToggleCell(ByVal wsDash As Worksheet, ByVal Target As Range)
    Dim prevDone As Long, newVal As Boolean, curDt As Date, promo As Long, myToken As Long
    gAnimToken = gAnimToken + 1
    myToken = gAnimToken
    gBusy = True
    Application.EnableEvents = False
    On Error GoTo Cleanup

    If IsDate(wsDash.Range("G8").Value) Then curDt = CDate(wsDash.Range("G8").Value) Else curDt = Date

    If Not Intersect(Target, wsDash.Range("F16:F25")) Is Nothing Then
        CaptureUndo wsDash
        prevDone = GetDoneCount(wsDash)
        newVal = Not IsCheckedVal(Target.Value2)
        Target.Value = newVal
        SyncOneCheckShape wsDash, "CHK_DAY_" & CStr(Target.Row - 15), newVal
        If Not newVal Then gLastCelebratedDate = 0
        SyncOneDashRowToVocab wsDash, Target.Row, curDt, newVal
        promo = 0
        If newVal Then promo = AutoPromoteNewWords()
        gBusy = False
        RunUnifiedTween myToken, prevDone, False
        If promo > 0 And gAnimToken = myToken Then ShowToast wsDash, GetMsg(34) & " " & CStr(promo) & " " & GetMsg(35)
        Exit Sub
    ElseIf Not Intersect(Target, wsDash.Range("B30:B35")) Is Nothing Then
        CompleteSRSRow wsDash, Target.Row, "", promo
        gBusy = False
        RunUnifiedTween myToken, -1, False
        If gAnimToken = myToken Then
            If promo > 0 Then ShowToast wsDash, GetMsg(34) & " " & CStr(promo) & " " & GetMsg(35) Else ShowToast wsDash, GetMsg(29)
        End If
        Exit Sub
    End If

Cleanup:
    Application.Calculation = XL_CALC_AUTO
    Application.EnableEvents = True
    gBusy = False
End Sub

Public Sub HandleDashChange(ByVal wsDash As Worksheet, ByVal Target As Range)
    If gBusy Then Exit Sub
    Dim curDt As Date, promo As Long, prevDone As Long, myToken As Long
    Dim cel As Range, chosenLvl As String, wTxt As String, foundRow As Long
    Dim wsVoc As Worksheet, anyChecked As Boolean

    If IsDate(wsDash.Range("G8").Value) Then curDt = CDate(wsDash.Range("G8").Value) Else curDt = Date

    If Not Intersect(Target, wsDash.Range("F16:F25,J8")) Is Nothing Then
        gAnimToken = gAnimToken + 1
        myToken = gAnimToken
        gBusy = True
        Application.EnableEvents = False
        On Error GoTo Cleanup

        CaptureUndo wsDash
        prevDone = GetDoneCount(wsDash)
        anyChecked = False
        If Not Intersect(Target, wsDash.Range("F16:F25")) Is Nothing Then
            For Each cel In Intersect(Target, wsDash.Range("F16:F25"))
                Dim ck As Boolean
                ck = IsCheckedVal(cel.Value2)
                SyncOneCheckShape wsDash, "CHK_DAY_" & CStr(cel.Row - 15), ck
                If ck Then
                    anyChecked = True
                    SyncOneDashRowToVocab wsDash, cel.Row, curDt, True
                Else
                    gLastCelebratedDate = 0
                    SyncOneDashRowToVocab wsDash, cel.Row, curDt, False
                End If
            Next cel
        End If
        promo = 0
        If anyChecked Then promo = AutoPromoteNewWords()
        gBusy = False
        RunUnifiedTween myToken, prevDone, False
        If promo > 0 And gAnimToken = myToken Then ShowToast wsDash, GetMsg(34) & " " & CStr(promo) & " " & GetMsg(35)
        Exit Sub
    End If

    If Not Intersect(Target, wsDash.Range("G16:G25")) Is Nothing Then
        gAnimToken = gAnimToken + 1
        myToken = gAnimToken
        gBusy = True
        Application.EnableEvents = False
        On Error GoTo Cleanup

        Set wsVoc = GetVocab()
        For Each cel In Intersect(Target, wsDash.Range("G16:G25"))
            wTxt = Trim$(CStr(cel.Value2))
            If Len(wTxt) = 0 Then
                wsDash.Cells(cel.Row, 6).Value = False
                wsDash.Cells(cel.Row, 9).Value = ""
                wsDash.Cells(cel.Row, 11).Value = ""
                SyncOneCheckShape wsDash, "CHK_DAY_" & CStr(cel.Row - 15), False
            Else
                foundRow = FindVocabRow(wsVoc, wTxt)
                If foundRow > 0 Then
                    Dim isMast As Boolean
                    isMast = (StrComp(Trim$(CStr(wsVoc.Cells(foundRow, 10).Value2)), GetMsg(24), vbTextCompare) = 0)
                    wsDash.Cells(cel.Row, 9).Value = wsVoc.Cells(foundRow, 4).Value2
                    wsDash.Cells(cel.Row, 11).Value = wsVoc.Cells(foundRow, 6).Value2
                    wsDash.Cells(cel.Row, 6).Value = isMast
                    SyncOneCheckShape wsDash, "CHK_DAY_" & CStr(cel.Row - 15), isMast
                Else
                    wsDash.Cells(cel.Row, 6).Value = False
                    wsDash.Cells(cel.Row, 9).Value = ""
                    wsDash.Cells(cel.Row, 11).Value = ""
                    SyncOneCheckShape wsDash, "CHK_DAY_" & CStr(cel.Row - 15), False
                End If
            End If
        Next cel
        gBusy = False
        RunUnifiedTween myToken, -1, False
        Exit Sub
    End If

    If Not Intersect(Target, wsDash.Range("B30:B35")) Is Nothing Then
        gAnimToken = gAnimToken + 1
        myToken = gAnimToken
        gBusy = True
        Application.EnableEvents = False
        On Error GoTo Cleanup
        promo = 0
        For Each cel In Intersect(Target, wsDash.Range("B30:B35"))
            If IsCheckedVal(cel.Value2) Then
                Dim pTmp As Long
                CompleteSRSRow wsDash, cel.Row, "", pTmp
                promo = promo + pTmp
            End If
        Next cel
        gBusy = False
        RunUnifiedTween myToken, -1, False
        If gAnimToken = myToken Then
            If promo > 0 Then ShowToast wsDash, GetMsg(34) & " " & CStr(promo) & " " & GetMsg(35) Else ShowToast wsDash, GetMsg(29)
        End If
        Exit Sub
    End If

    If Not Intersect(Target, wsDash.Range("Q30:S35")) Is Nothing Then
        gAnimToken = gAnimToken + 1
        myToken = gAnimToken
        gBusy = True
        Application.EnableEvents = False
        On Error GoTo Cleanup
        Set cel = Intersect(Target, wsDash.Range("Q30:S35")).Cells(1, 1)
        chosenLvl = Trim$(CStr(cel.Value2))
        If Len(chosenLvl) > 0 Then
            CompleteSRSRow wsDash, cel.Row, chosenLvl, promo
            gBusy = False
            RunUnifiedTween myToken, -1, False
            If gAnimToken = myToken Then
                If promo > 0 Then ShowToast wsDash, GetMsg(34) & " " & CStr(promo) & " " & GetMsg(35) Else ShowToast wsDash, GetMsg(29)
            End If
            Exit Sub
        End If
        GoTo Cleanup
    End If

    If Not Intersect(Target, wsDash.Range("G8")) Is Nothing Then
        If IsDate(wsDash.Range("G8").Value) Then
            gAnimToken = gAnimToken + 1
            myToken = gAnimToken
            gBusy = True
            Application.EnableEvents = False
            On Error GoTo Cleanup
            LoadDayFromHistory wsDash, CDate(wsDash.Range("G8").Value)
            gLastCelebratedDate = 0
            gBusy = False
            RunUnifiedTween myToken, -1, False
            Exit Sub
        End If
    End If
    Exit Sub

Cleanup:
    Application.Calculation = XL_CALC_AUTO
    Application.EnableEvents = True
    gBusy = False
End Sub

' =============================================================================
' DAY NAVIGATION BUTTONS (AUTO-SAVE CURRENT DAY -> SMOOTH TWEEN TO TARGET DAY!)
' =============================================================================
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
    If IsDate(wsDash.Range("G8").Value) Then curDt = CDate(wsDash.Range("G8").Value) Else curDt = Date
    NavigateToDate DateAdd("d", deltaDays, curDt)
End Sub

Private Sub NavigateToDate(ByVal newDt As Date)
    Dim wsDash As Worksheet, myToken As Long
    Set wsDash = GetDash()

    CaptureUndo wsDash
    gAnimToken = gAnimToken + 1
    myToken = gAnimToken
    gBusy = True
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = XL_CALC_MANUAL
    On Error GoTo Cleanup

    SaveHistorySnapshotOnly wsDash
    wsDash.Range("G8").Value = newDt
    LoadDayFromHistory wsDash, newDt
    gLastCelebratedDate = 0

    Application.Calculation = XL_CALC_AUTO
    Application.ScreenUpdating = True
    gBusy = False
    RunUnifiedTween myToken, -1, False
    If gAnimToken = myToken Then ShowToast wsDash, GetMsg(11) & " " & Format$(newDt, "dd/mm/yyyy")
    Exit Sub

Cleanup:
    Application.Calculation = XL_CALC_AUTO
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    gBusy = False
End Sub

' =============================================================================
' STATS SHEET (MONTHLY / YEARLY / WEEKLY CONTROLS)
' =============================================================================
Public Sub HandleStatsChange(ByVal wsSt As Worksheet, ByVal Target As Range)
    If gBusy Then Exit Sub
    If Intersect(Target, wsSt.Range("C4,E4,G4")) Is Nothing Then Exit Sub
    gBusy = True
    Application.EnableEvents = False
    On Error GoTo Cleanup
    SaveHistorySnapshotOnly GetDash()
    SnapAllDisplayToTargets GetDash()
Cleanup:
    Application.EnableEvents = True
    gBusy = False
End Sub

Public Sub BtnPrevMonth()
    ShiftStatsMonth -1
End Sub

Public Sub BtnThisMonth()
    Dim wsSt As Worksheet
    Set wsSt = GetStats()
    gBusy = True
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = XL_CALC_MANUAL
    On Error GoTo Cleanup

    SaveHistorySnapshotOnly GetDash()
    wsSt.Range("C4").Value = Month(Date)
    wsSt.Range("E4").Value = Year(Date)
    wsSt.Range("G4").Value = GetMsg(28)
    Application.Calculation = XL_CALC_AUTO
    Application.Calculate
    SnapAllDisplayToTargets GetDash()
    ShowToast wsSt, GetMsg(30) & " " & Format$(Month(Date), "00") & "/" & CStr(Year(Date))

Cleanup:
    Application.Calculation = XL_CALC_AUTO
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    gBusy = False
End Sub

Public Sub BtnNextMonth()
    ShiftStatsMonth 1
End Sub

Private Sub ShiftStatsMonth(ByVal deltaM As Long)
    Dim wsSt As Worksheet, m As Long, y As Long
    Set wsSt = GetStats()
    m = CLng(Val(wsSt.Range("C4").Value2))
    y = CLng(Val(wsSt.Range("E4").Value2))
    If m < 1 Or m > 12 Then m = Month(Date)
    If y < 2020 Or y > 2099 Then y = Year(Date)
    m = m + deltaM
    If m < 1 Then
        m = 12: y = y - 1
    ElseIf m > 12 Then
        m = 1: y = y + 1
    End If

    gBusy = True
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = XL_CALC_MANUAL
    On Error GoTo Cleanup

    SaveHistorySnapshotOnly GetDash()
    wsSt.Range("C4").Value = m
    wsSt.Range("E4").Value = y
    Application.Calculation = XL_CALC_AUTO
    Application.Calculate
    SnapAllDisplayToTargets GetDash()
    ShowToast wsSt, GetMsg(30) & " " & Format$(m, "00") & "/" & CStr(y)

Cleanup:
    Application.Calculation = XL_CALC_AUTO
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    gBusy = False
End Sub

' =============================================================================
' FX TOGGLE, FLASHCARDS & DEMO CELEBRATION
' =============================================================================
Public Sub BtnToggleFX()
    Dim curOn As Boolean
    curOn = IsFXOn()
    GetStats().Range("AB1").Value = Not curOn
    SyncFXButtonStyle
    SnapAllDisplayToTargets GetDash()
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
End Sub

Public Sub BtnToggleHideWord()
    Dim wsSt As Worksheet, cur As Boolean
    Set wsSt = GetStats()
    cur = (UCase$(Trim$(CStr(wsSt.Range("AB19").Value2))) = "TRUE")
    wsSt.Range("AB19").Value = Not cur
    SyncFlashcardButtons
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
    Dim wsDash As Worksheet, myToken As Long
    Set wsDash = GetDash()
    wsDash.Activate
    gAnimToken = gAnimToken + 1
    myToken = gAnimToken
    RunUnifiedTween myToken, 0, True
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
    On Error GoTo 0
End Sub

Public Sub ShowToast(ByVal ws As Worksheet, ByVal msgText As String)
    If ws Is Nothing Or Len(Trim$(msgText)) = 0 Then Exit Sub
    On Error GoTo SafeExit
    DismissToast

    Dim tW As Single, tH As Single, tL As Single, tT As Single
    If ws.Index = 2 Then
        tL = CSng(ws.Range("K8").Left) + 2!
        tT = CSng(ws.Range("K8").Top) + 2!
        tW = CSng(ws.Range("K8:S8").Width) - 4!
        tH = CSng(ws.Range("K8").Height) - 4!
    Else
        tL = CSng(ws.Range("H4").Left) + 2!
        tT = CSng(ws.Range("H4").Top) + 2!
        tW = CSng(ws.Range("H4:K4").Width) - 4!
        tH = CSng(ws.Range("H4").Height) - 4!
    End If

    Dim toast As Shape
    Set toast = ws.Shapes.AddShape(MSO_ROUNDED_RECT, tL, tT, tW, tH)
    toast.Name = "FX_TOAST"
    toast.Adjustments(1) = 0.35
    toast.Fill.Solid
    toast.Fill.ForeColor.RGB = HexToRgb(GetMsg(26), RGB(255, 214, 227))
    toast.Line.Visible = MSO_TRUE
    toast.Line.ForeColor.RGB = HexToRgb(GetMsg(2), RGB(217, 107, 138))
    toast.Line.Weight = 1.2
    With toast.TextFrame2
        .WordWrap = MSO_FALSE
        .VerticalAnchor = 3
        .MarginLeft = 8: .MarginRight = 8: .MarginTop = 0: .MarginBottom = 0
        With .TextRange
            .Text = msgText
            .ParagraphFormat.Alignment = 2
            With .Font
                .Name = "Be Vietnam Pro"
                .Size = 9.5!
                .Bold = MSO_TRUE
                .Fill.ForeColor.RGB = HexToRgb(GetMsg(5), RGB(78, 54, 46))
            End With
        End With
    End With
    gToastDue = Now + TimeSerial(0, 0, 3)
    gToastActive = True
    Application.OnTime EarliestTime:=gToastDue, Procedure:="DismissToast", Schedule:=True
SafeExit:
End Sub
