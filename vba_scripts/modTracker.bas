Attribute VB_Name = "modTracker"
Option Explicit

' =============================================================================
' Vocabulary Tracker for Everyone by Dyu -- Unified Ultra-Smooth Pro Engine (v5.0)
' Works identically across ALL 20 templates (01-20)
'   - Custom 1-Click Pastel Rounded-Rectangle CheckBox Shapes (CHK_DAY_1..10, CHK_SRS_1..6)
'   - ZERO flicker: NO CalculateFull, NO ActiveSheet.Calculate, NO Chart.Refresh,
'     NO DoEvents/Wait or heavy disk writes during normal word check-offs!
'   - Pre-placed SPR_HERO_S0..S5, CELEB_BANNER (Col B:D Row 10 above Pet Frame),
'     & FX_SPARK_1..10 (<0.75s celebrate burst ONLY on <100% -> 100% transition!)
'   - Pure 100% ASCII source; reads all Vietnamese Unicode text & colors from Col AA:AB!
' =============================================================================

#If Mac Then
#ElseIf VBA7 Then
Private Declare PtrSafe Sub ApiSleep Lib "kernel32" Alias "Sleep" (ByVal dwMilliseconds As Long)
#Else
Private Declare Sub ApiSleep Lib "kernel32" Alias "Sleep" (ByVal dwMilliseconds As Long)
#End If

Private Const MSO_ROUNDED_RECT As Long = 5
Private Const MSO_FALSE As Long = 0
Private Const MSO_TRUE As Long = -1
Private Const XL_CALC_MANUAL As Long = -4135
Private Const XL_SHEET_VERY_HIDDEN As Long = 2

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
Private gLastSpriteStage As Long

' =============================================================================
' SHEET & CONFIG HELPERS (100% PURE ASCII)
' =============================================================================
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
    If GetHistory Is Nothing Then
        If ThisWorkbook.Worksheets.Count >= 5 Then
            Set GetHistory = ThisWorkbook.Worksheets(5)
        End If
    End If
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

Private Sub GentlePauseMs(ByVal ms As Long)
    #If Mac Then
        Dim t0 As Double, sec As Double
        sec = CDbl(ms) / 1000#
        t0 = Timer
        Do While (Timer - t0) < sec
        Loop
    #Else
        ApiSleep ms
    #End If
End Sub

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

' =============================================================================
' PASTEL ROUNDED CHECKBOX SHAPE SYNC (O(1) ZERO-FLICKER UPDATES)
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
' WORKBOOK INIT, AUTOSAVE & O(1) SPRITE + CELEBRATION BANNER SYNC (<1ms)
' =============================================================================
Public Sub InitTrackerWorkbook()
    On Error Resume Next
    Dim wsH As Worksheet, wsDash As Worksheet
    Set wsH = GetHistory()
    If Not wsH Is Nothing Then
        If wsH.Visible <> XL_SHEET_VERY_HIDDEN Then wsH.Visible = XL_SHEET_VERY_HIDDEN
    End If
    gLastSpriteStage = -1
    Set wsDash = GetDash()
    CleanupAllFX
    SyncAllCheckShapes wsDash
    SyncPetSprite False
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

Private Sub ApplyStageAndBannerVisibility(ByVal wsDash As Worksheet, ByVal st As Long, ByVal isFullDone As Boolean)
    Dim k As Long, shp As Shape
    On Error Resume Next
    If st <> gLastSpriteStage Then
        For k = 0 To 5
            Set shp = wsDash.Shapes("SPR_HERO_S" & CStr(k))
            If Not shp Is Nothing Then
                shp.Visible = IIf(k = st, MSO_TRUE, MSO_FALSE)
            End If
        Next k
        gLastSpriteStage = st
    End If

    Dim cb As Shape
    Set cb = wsDash.Shapes("CELEB_BANNER")
    If Not cb Is Nothing Then
        Dim targetVis As Long
        targetVis = IIf(isFullDone, MSO_TRUE, MSO_FALSE)
        If cb.Visible <> targetVis Then cb.Visible = targetVis
    End If
    On Error GoTo 0
End Sub

Public Sub SyncPetSprite(ByVal allowCelebrate As Boolean, Optional ByVal prevDone As Long = -1)
    Dim wsDash As Worksheet
    Dim doneCnt As Long, targetCnt As Long, st As Long
    Dim curDtKey As Long

    Set wsDash = GetDash()
    doneCnt = GetDoneCount(wsDash)
    targetCnt = GetDailyTarget(wsDash)
    st = ComputeStage0to5(doneCnt, targetCnt)

    ApplyStageAndBannerVisibility wsDash, st, (doneCnt >= targetCnt)

    If allowCelebrate And (doneCnt >= targetCnt) And IsFXOn() Then
        Dim crossed100 As Boolean
        crossed100 = (prevDone < 0) Or (prevDone < targetCnt)
        curDtKey = 0
        If IsDate(wsDash.Range("G8").Value) Then curDtKey = CLng(CDate(wsDash.Range("G8").Value))
        If crossed100 And curDtKey <> gLastCelebratedDate Then
            gLastCelebratedDate = curDtKey
            PlayFastCelebration wsDash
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
    Dim wsDash As Worksheet, i As Long
    Dim prevCalc As Long
    Set wsDash = GetDash()

    gBusy = True
    prevCalc = Application.Calculation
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
    Application.Calculation = prevCalc
    gLastSpriteStage = -1
    SyncPetSprite False
    Application.ScreenUpdating = True
    ShowToast wsDash, GetMsg(15)

Cleanup:
    Application.Calculation = prevCalc
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    gBusy = False
End Sub

' =============================================================================
' AUTO-PROMOTE PIPELINE: Moi hoc -> Dang on (max 10 words when 0 Dang on left!)
' =============================================================================
Public Function AutoPromoteNewWords() As Long
    Dim wsVoc As Worksheet
    Dim lastVoc As Long, r As Long
    Dim lblRev As String, lblNew As String
    Dim revCount As Long, promoted As Long
    Dim arr As Variant

    Set wsVoc = GetVocab()
    lblRev = GetMsg(27) ' "Dang on"
    lblNew = GetMsg(25) ' "Moi hoc"
    lastVoc = wsVoc.Cells(wsVoc.Rows.Count, 3).End(xlUp).Row
    If lastVoc < 8 Then Exit Function

    arr = wsVoc.Range("C8:J" & CStr(lastVoc)).Value2
    revCount = 0
    For r = 1 To UBound(arr, 1)
        If Len(Trim$(CStr(arr(r, 1)))) > 0 Then
            If StrComp(Trim$(CStr(arr(r, 8))), lblRev, vbTextCompare) = 0 Then
                revCount = revCount + 1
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
    Dim wsH As Worksheet
    Dim curDt As Date, dtKey As String
    Dim targetCnt As Long, doneCnt As Long
    Dim rowIdx As Long, i As Long
    Dim buf(1 To 1, 1 To 44) As Variant

    If IsDate(wsDash.Range("G8").Value) Then
        curDt = CDate(wsDash.Range("G8").Value)
    Else
        curDt = Date
    End If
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
    Dim wsVoc As Worksheet
    Dim wTxt As String, pTxt As String, mTxt As String
    Dim isDone As Boolean, foundRow As Long, lastVoc As Long
    Dim lblMaster As String, lblRev As String

    wTxt = Trim$(CStr(wsDash.Cells(rowNum, 7).Value2))
    If Len(wTxt) = 0 Then Exit Sub

    Set wsVoc = GetVocab()
    lblMaster = GetMsg(24) ' Thuoc long
    lblRev = GetMsg(27)    ' Dang on
    isDone = IsCheckedVal(wsDash.Cells(rowNum, 6).Value2)

    foundRow = FindVocabRow(wsVoc, wTxt)
    If foundRow > 0 Then
        Dim prevLvl As String
        prevLvl = Trim$(CStr(wsVoc.Cells(foundRow, 10).Value2))
        If isDone Then
            If StrComp(prevLvl, lblMaster, vbTextCompare) <> 0 Then
                wsVoc.Cells(foundRow, 10).Value = lblMaster
            End If
            If incReviewOnCheck And StrComp(prevLvl, lblMaster, vbTextCompare) <> 0 Then
                wsVoc.Cells(foundRow, 11).Value = CLng(Val(wsVoc.Cells(foundRow, 11).Value2)) + 1
            ElseIf CLng(Val(wsVoc.Cells(foundRow, 11).Value2)) < 1 Then
                wsVoc.Cells(foundRow, 11).Value = 1
            End If
            wsVoc.Cells(foundRow, 15).Value = curDt
        Else
            If StrComp(prevLvl, lblRev, vbTextCompare) <> 0 Then
                wsVoc.Cells(foundRow, 10).Value = lblRev
            End If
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
    If IsDate(wsDash.Range("G8").Value) Then
        curDt = CDate(wsDash.Range("G8").Value)
    Else
        curDt = Date
    End If
    SaveHistorySnapshotOnly wsDash
    For i = 1 To 10
        SyncOneDashRowToVocab wsDash, 15 + i, curDt, False
    Next i
End Sub

Public Sub LoadDayFromHistory(ByVal wsDash As Worksheet, ByVal targetDt As Date)
    Dim wsH As Worksheet, wsVoc As Worksheet
    Dim dtKey As String, rowIdx As Long, i As Long
    Dim buf As Variant
    Dim lastVoc As Long, r As Long, slot As Long
    Dim lblMaster As String, isMastered As Boolean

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
        tmp = arr(i)
        arr(i) = arr(j)
        arr(j) = tmp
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
    Dim prevCalc As Long
    Dim r As Long, i As Long, lastVoc As Long
    Dim doneCnt As Long, targetCnt As Long, isPartial As Boolean
    Dim keepWords(1 To 10) As String, keepCnt As Long
    Dim targetRows(1 To 10) As Long, needCnt As Long
    Dim prevFirstWord As String
    Dim lblRev As String, lblNew As String, lblMaster As String
    Dim poolA() As Long, nA As Long
    Dim poolB() As Long, nB As Long
    Dim poolC() As Long, nC As Long
    Dim chosen(1 To 10) As Long, cCnt As Long
    Dim wTxt As String, lvl As String, idx As Long

    Set wsDash = GetDash()
    Set wsVoc = GetVocab()

    gDiceSpin = gDiceSpin + 1
    Randomize Timer + CDbl(gDiceSpin) * 13.37#

    CaptureUndo wsDash
    prevFirstWord = Trim$(CStr(wsDash.Cells(16, 7).Value2))

    gBusy = True
    prevCalc = Application.Calculation
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = XL_CALC_MANUAL
    On Error GoTo Cleanup

    doneCnt = GetDoneCount(wsDash)
    targetCnt = GetDailyTarget(wsDash)
    isPartial = (doneCnt > 0 And doneCnt < targetCnt)

    keepCnt = 0
    needCnt = 0
    For r = 16 To 25
        wTxt = Trim$(CStr(wsDash.Cells(r, 7).Value2))
        If isPartial And Len(wTxt) > 0 And IsCheckedVal(wsDash.Cells(r, 6).Value2) Then
            keepCnt = keepCnt + 1
            keepWords(keepCnt) = wTxt
        Else
            needCnt = needCnt + 1
            targetRows(needCnt) = r
        End If
    Next r

    lblMaster = GetMsg(24)
    lblNew = GetMsg(25)
    lblRev = GetMsg(27)
    lastVoc = wsVoc.Cells(wsVoc.Rows.Count, 3).End(xlUp).Row
    If lastVoc < 8 Then lastVoc = 8

    ReDim poolA(1 To lastVoc)
    ReDim poolB(1 To lastVoc)
    ReDim poolC(1 To lastVoc)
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
            wsDash.Cells(r, 7).Value = ""
            wsDash.Cells(r, 9).Value = ""
            wsDash.Cells(r, 11).Value = ""
        End If
    Next i

    gLastCelebratedDate = 0
    SaveHistorySnapshotOnly wsDash

    Application.Calculation = prevCalc
    gLastSpriteStage = -1
    SyncPetSprite False
    Application.ScreenUpdating = True

    If isPartial Then
        ShowToast wsDash, GetMsg(33)
    Else
        ShowToast wsDash, GetMsg(32)
    End If

Cleanup:
    Application.Calculation = prevCalc
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    gBusy = False
End Sub

' =============================================================================
' 1-CLICK SRS QUICK REVIEW (`B30:B35` / CHK_SRS_1..6) & MUC ON DROPDOWN (`Q30:S35`)
' =============================================================================
Private Sub CompleteSRSRow(ByVal wsDash As Worksheet, ByVal rowNum As Long, ByVal forcedLevel As String, ByRef promotedOut As Long)
    Dim wsVoc As Worksheet
    Dim wTxt As String, curDt As Date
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
    lblMaster = GetMsg(24)
    lblNew = GetMsg(25)
    lblRev = GetMsg(27)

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
        If StrComp(newLvl, lblMaster, vbTextCompare) = 0 Then
            promotedOut = AutoPromoteNewWords()
        End If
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
'   - Zero ScreenUpdating churn / Zero CalculateFull / Zero disk snapshot spam!
' =============================================================================
Public Sub ToggleVocabCheck()
    On Error GoTo Cleanup
    If gBusy Then Exit Sub

    Dim callerName As String, wsDash As Worksheet
    Dim idx As Long, rowNum As Long
    Dim prevDone As Long, targetCnt As Long
    Dim newVal As Boolean, curDt As Date, promo As Long

    callerName = CStr(Application.Caller)
    If Len(callerName) = 0 Then Exit Sub
    Set wsDash = GetDash()

    gBusy = True
    Application.EnableEvents = False

    If IsDate(wsDash.Range("G8").Value) Then curDt = CDate(wsDash.Range("G8").Value) Else curDt = Date

    If Left$(callerName, 8) = "CHK_DAY_" Then
        idx = CLng(Val(Mid$(callerName, 9)))
        If idx < 1 Or idx > 10 Then GoTo Cleanup
        rowNum = 15 + idx

        CaptureUndo wsDash
        prevDone = GetDoneCount(wsDash)
        targetCnt = GetDailyTarget(wsDash)

        newVal = Not IsCheckedVal(wsDash.Cells(rowNum, 6).Value2)
        wsDash.Cells(rowNum, 6).Value = newVal
        SyncOneCheckShape wsDash, callerName, newVal
        If Not newVal Then gLastCelebratedDate = 0

        SyncOneDashRowToVocab wsDash, rowNum, curDt, newVal
        promo = 0
        If newVal Then promo = AutoPromoteNewWords()

        ' Enable events cleanly BEFORE possible <0.75s celebration transition
        Application.EnableEvents = True
        gBusy = False

        SyncPetSprite True, prevDone
        If promo > 0 Then ShowToast wsDash, GetMsg(34) & " " & CStr(promo) & " " & GetMsg(35)
        Exit Sub

    ElseIf Left$(callerName, 8) = "CHK_SRS_" Then
        idx = CLng(Val(Mid$(callerName, 9)))
        If idx < 1 Or idx > 6 Then GoTo Cleanup
        rowNum = 29 + idx
        CompleteSRSRow wsDash, rowNum, "", promo
        Application.EnableEvents = True
        gBusy = False
        If promo > 0 Then
            ShowToast wsDash, GetMsg(34) & " " & CStr(promo) & " " & GetMsg(35)
        Else
            ShowToast wsDash, GetMsg(29)
        End If
        Exit Sub
    End If

Cleanup:
    Application.EnableEvents = True
    gBusy = False
End Sub

Public Sub OnDashCheckBoxClick()
    ' Backwards-compatible fallback alias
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
    Dim prevDone As Long, newVal As Boolean, curDt As Date, promo As Long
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
        Application.EnableEvents = True
        gBusy = False
        SyncPetSprite True, prevDone
        If promo > 0 Then ShowToast wsDash, GetMsg(34) & " " & CStr(promo) & " " & GetMsg(35)
        Exit Sub
    ElseIf Not Intersect(Target, wsDash.Range("B30:B35")) Is Nothing Then
        CompleteSRSRow wsDash, Target.Row, "", promo
        Application.EnableEvents = True
        gBusy = False
        If promo > 0 Then ShowToast wsDash, GetMsg(34) & " " & CStr(promo) & " " & GetMsg(35) Else ShowToast wsDash, GetMsg(29)
        Exit Sub
    End If

Cleanup:
    Application.EnableEvents = True
    gBusy = False
End Sub

Public Sub HandleDashChange(ByVal wsDash As Worksheet, ByVal Target As Range)
    If gBusy Then Exit Sub
    Dim curDt As Date, promo As Long, prevDone As Long
    Dim cel As Range, chosenLvl As String, wTxt As String, foundRow As Long
    Dim wsVoc As Worksheet, anyChecked As Boolean

    If IsDate(wsDash.Range("G8").Value) Then curDt = CDate(wsDash.Range("G8").Value) Else curDt = Date

    ' Case 1: Daily 10-word Checklist (F16:F25) or Daily Target (J8)
    If Not Intersect(Target, wsDash.Range("F16:F25,J8")) Is Nothing Then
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

        Application.EnableEvents = True
        gBusy = False
        SyncPetSprite True, prevDone
        If promo > 0 Then ShowToast wsDash, GetMsg(34) & " " & CStr(promo) & " " & GetMsg(35)
        Exit Sub
    End If

    ' Case 2: Hybrid Dropdown OR Manual Word Input in Dashboard Word Col (G16:G25)
    If Not Intersect(Target, wsDash.Range("G16:G25")) Is Nothing Then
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
        Application.EnableEvents = True
        gBusy = False
        SyncPetSprite False
        Exit Sub
    End If

    ' Case 3: SRS Quick Review Checkbox (B30:B35)
    If Not Intersect(Target, wsDash.Range("B30:B35")) Is Nothing Then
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
        Application.EnableEvents = True
        gBusy = False
        If promo > 0 Then ShowToast wsDash, GetMsg(34) & " " & CStr(promo) & " " & GetMsg(35) Else ShowToast wsDash, GetMsg(29)
        Exit Sub
    End If

    ' Case 4: SRS Quick Mastery Dropdown (Q30:S35)
    If Not Intersect(Target, wsDash.Range("Q30:S35")) Is Nothing Then
        gBusy = True
        Application.EnableEvents = False
        On Error GoTo Cleanup

        Set cel = Intersect(Target, wsDash.Range("Q30:S35")).Cells(1, 1)
        chosenLvl = Trim$(CStr(cel.Value2))
        If Len(chosenLvl) > 0 Then
            CompleteSRSRow wsDash, cel.Row, chosenLvl, promo
            Application.EnableEvents = True
            gBusy = False
            If promo > 0 Then ShowToast wsDash, GetMsg(34) & " " & CStr(promo) & " " & GetMsg(35) Else ShowToast wsDash, GetMsg(29)
            Exit Sub
        End If
        GoTo Cleanup
    End If

    ' Case 5: Manual change on Dashboard Date cell (G8)
    If Not Intersect(Target, wsDash.Range("G8")) Is Nothing Then
        If IsDate(wsDash.Range("G8").Value) Then
            gBusy = True
            Application.EnableEvents = False
            On Error GoTo Cleanup
            LoadDayFromHistory wsDash, CDate(wsDash.Range("G8").Value)
            gLastCelebratedDate = 0
            gLastSpriteStage = -1
            Application.EnableEvents = True
            gBusy = False
            SyncPetSprite False
            Exit Sub
        End If
    End If
    Exit Sub

Cleanup:
    Application.EnableEvents = True
    gBusy = False
End Sub

' =============================================================================
' DAY NAVIGATION BUTTONS (AUTO-SAVE CURRENT DAY -> LOAD TARGET DAY SMOOTHLY!)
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
    Dim wsDash As Worksheet
    Dim prevCalc As Long
    Set wsDash = GetDash()

    CaptureUndo wsDash
    gBusy = True
    prevCalc = Application.Calculation
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = XL_CALC_MANUAL
    On Error GoTo Cleanup

    SaveHistorySnapshotOnly wsDash
    wsDash.Range("G8").Value = newDt
    LoadDayFromHistory wsDash, newDt
    gLastCelebratedDate = 0
    gLastSpriteStage = -1

    Application.Calculation = prevCalc
    SyncPetSprite False
    Application.ScreenUpdating = True
    ShowToast wsDash, GetMsg(11) & " " & Format$(newDt, "dd/mm/yyyy")

Cleanup:
    Application.Calculation = prevCalc
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    gBusy = False
End Sub

' =============================================================================
' STATS SHEET (MONTHLY / YEARLY / WEEKLY CONTROLS & SMOOTH SWITCHING!)
' =============================================================================
Public Sub HandleStatsChange(ByVal wsSt As Worksheet, ByVal Target As Range)
    If gBusy Then Exit Sub
    If Intersect(Target, wsSt.Range("C4,E4,G4")) Is Nothing Then Exit Sub
    gBusy = True
    Application.EnableEvents = False
    On Error GoTo Cleanup
    SaveHistorySnapshotOnly GetDash()
Cleanup:
    Application.EnableEvents = True
    gBusy = False
End Sub

Public Sub BtnPrevMonth()
    ShiftStatsMonth -1
End Sub

Public Sub BtnThisMonth()
    Dim wsSt As Worksheet, prevCalc As Long
    Set wsSt = GetStats()
    gBusy = True
    prevCalc = Application.Calculation
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = XL_CALC_MANUAL
    On Error GoTo Cleanup

    SaveHistorySnapshotOnly GetDash()
    wsSt.Range("C4").Value = Month(Date)
    wsSt.Range("E4").Value = Year(Date)
    wsSt.Range("G4").Value = GetMsg(28)
    Application.Calculation = prevCalc
    Application.ScreenUpdating = True
    ShowToast wsSt, GetMsg(30) & " " & Format$(Month(Date), "00") & "/" & CStr(Year(Date))

Cleanup:
    Application.Calculation = prevCalc
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    gBusy = False
End Sub

Public Sub BtnNextMonth()
    ShiftStatsMonth 1
End Sub

Private Sub ShiftStatsMonth(ByVal deltaM As Long)
    Dim wsSt As Worksheet, m As Long, y As Long, prevCalc As Long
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
    prevCalc = Application.Calculation
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = XL_CALC_MANUAL
    On Error GoTo Cleanup

    SaveHistorySnapshotOnly GetDash()
    wsSt.Range("C4").Value = m
    wsSt.Range("E4").Value = y
    Application.Calculation = prevCalc
    Application.ScreenUpdating = True
    ShowToast wsSt, GetMsg(30) & " " & Format$(m, "00") & "/" & CStr(y)

Cleanup:
    Application.Calculation = prevCalc
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    gBusy = False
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
    Dim wsDash As Worksheet
    Set wsDash = GetDash()
    wsDash.Activate
    SyncPetSprite False
    PlayFastCelebration wsDash
End Sub

' =============================================================================
' ULTRA-FAST CELEBRATION (<0.75s): PRE-PLACED CELEB_BANNER (B10:D10) & FX_SPARK_1..10
' =============================================================================
Public Sub CleanupParticles(ByVal ws As Worksheet)
    If ws Is Nothing Then Exit Sub
    On Error Resume Next
    Dim k As Long
    For k = 1 To 10
        ws.Shapes("FX_SPARK_" & CStr(k)).Visible = MSO_FALSE
    Next k
    On Error GoTo 0
End Sub

Public Sub DismissToast()
    On Error Resume Next
    If gToastActive Then
        Application.OnTime EarliestTime:=gToastDue, Procedure:="DismissToast", Schedule:=False
        gToastActive = False
    End If
    Dim ws As Worksheet, wsDash As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        ws.Shapes("FX_TOAST").Delete
    Next ws
    Set wsDash = GetDash()
    wsDash.Shapes("CELEB_BANNER").Visible = IIf(GetDoneCount(wsDash) >= GetDailyTarget(wsDash), MSO_TRUE, MSO_FALSE)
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
    ' On Dashboard: floats cleanly over B8:D8 (Row 8 Left, BELOW B1:D6 Title Plaque and ABOVE Pet Frame!)
    If ws Is Nothing Or Len(Trim$(msgText)) = 0 Then Exit Sub
    On Error GoTo SafeExit
    DismissToast

    Dim tW As Single, tH As Single, tL As Single, tT As Single
    If ws.Index = 2 Then
        tL = CSng(ws.Range("B8").Left) + 1!
        tT = CSng(ws.Range("B8").Top) + 1!
        tW = CSng(ws.Range("B8:D8").Width) - 2!
        tH = CSng(ws.Range("B8").Height) - 2!
        If tW < 180! Then tW = 240!
        If tH < 28! Then tH = 32!
    Else
        tL = CSng(ws.Range("B2").Left) + 2!
        tT = CSng(ws.Range("B2").Top) + 2!
        tW = 320!: tH = 34!
    End If

    Dim toast As Shape
    Set toast = ws.Shapes.AddShape(MSO_ROUNDED_RECT, tL, tT, tW, tH)
    toast.Name = "FX_TOAST"
    toast.Adjustments(1) = 0.28
    toast.Fill.Solid
    toast.Fill.ForeColor.RGB = HexToRgb(GetMsg(26), RGB(255, 214, 227))
    toast.Line.Visible = MSO_TRUE
    toast.Line.ForeColor.RGB = HexToRgb(GetMsg(2), RGB(217, 107, 138))
    toast.Line.Weight = 1.4
    With toast.TextFrame2
        .WordWrap = MSO_TRUE
        .VerticalAnchor = 3
        .MarginLeft = 6: .MarginRight = 6: .MarginTop = 2: .MarginBottom = 2
        With .TextRange
            .Text = msgText
            .ParagraphFormat.Alignment = 2
            With .Font
                .Name = "Be Vietnam Pro"
                .Size = 9!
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

Public Sub PlayFastCelebration(ByVal ws As Worksheet)
    ' Runs in <0.75s using ONLY pre-placed CELEB_BANNER (B10:D10) & FX_SPARK_1..10 (ZERO Add/Delete!)
    If Not IsFXOn() Then Exit Sub
    On Error GoTo WipeFX

    Dim cb As Shape
    Set cb = ws.Shapes("CELEB_BANNER")
    If Not cb Is Nothing Then cb.Visible = MSO_TRUE

    Dim k As Long, stepIdx As Long, sp As Shape
    Dim origTop(1 To 10) As Single, origLeft(1 To 10) As Single
    For k = 1 To 10
        Set sp = ws.Shapes("FX_SPARK_" & CStr(k))
        If Not sp Is Nothing Then
            origLeft(k) = sp.Left
            origTop(k) = sp.Top
            sp.Visible = MSO_TRUE
        End If
    Next k

    For stepIdx = 1 To 6
        For k = 1 To 10
            Set sp = ws.Shapes("FX_SPARK_" & CStr(k))
            If Not sp Is Nothing Then
                sp.Top = origTop(k) + CSng(stepIdx) * 3.5!
                sp.Left = origLeft(k) + CSng(Sin(CDbl(k + stepIdx))) * 2.5!
            End If
        Next k
        GentlePauseMs 95
    Next stepIdx

    For k = 1 To 10
        Set sp = ws.Shapes("FX_SPARK_" & CStr(k))
        If Not sp Is Nothing Then
            sp.Left = origLeft(k)
            sp.Top = origTop(k)
            sp.Visible = MSO_FALSE
        End If
    Next k

WipeFX:
    CleanupParticles ws
End Sub

Public Sub PlayPetCelebration(ByVal ws As Worksheet, ByVal anchorName As String, ByVal toastMsg As String)
    PlayFastCelebration ws
End Sub
