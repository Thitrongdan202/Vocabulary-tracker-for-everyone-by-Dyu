Attribute VB_Name = "modTracker"
Option Explicit

' =============================================================================
' Vocabulary Tracker for Everyone by Dyu -- Unified Pro Engine (v4.5)
' Works across ALL 10 templates (01-05 Cats & 06-10 Japanese Dogs)
'   - Strictly 4 visible tabs ONLY (Sheet5 `_History` is xlSheetVeryHidden!)
'   - Native 1-Click Boolean Checkboxes (Excel 365 CellControl + Legacy 1-Click!)
'   - True 2-Way Sync: Dashboard <-> Kho Tu Vung (Muc on + Trang thai on + Auto-Promote!)
'   - Hybrid Dropdown + Free Manual Typing on Dashboard (`G16:G25`) with Auto-Fill!
'   - Repeatable Fisher-Yates `BtnRollDice` (keeps checked words on partial days; full reroll on 0% or 100%!)
'   - Top-Left Corner Celebration Toast & Left-Column Petals (ZERO overlap over tables!)
'   - Dynamic Calendar Month/Year/Week Controls + Zero-Flicker Save/Load Guard
' =============================================================================

Private Const MSO_ROUNDED_RECT As Long = 5
Private Const MSO_OVAL As Long = 9
Private Const MSO_HEART As Long = 21
Private Const MSO_STAR_5 As Long = 92
Private Const MSO_STAR_4 As Long = 187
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

' =============================================================================
' SHEET & CONFIG HELPERS (100% PURE ASCII)
' =============================================================================
Private Function GetDash() As Worksheet
    Set GetDash = ThisWorkbook.Worksheets(2) ' Sheet 2: Cat/Dog Dashboard
End Function

Private Function GetVocab() As Worksheet
    Set GetVocab = ThisWorkbook.Worksheets(3) ' Sheet 3: Vocab Bank
End Function

Private Function GetStats() As Worksheet
    Set GetStats = ThisWorkbook.Worksheets(4) ' Sheet 4: Stats + Hidden Cfg (Cols AA:AB)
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

Private Function HasNativeCheckbox(ByVal c As Range) As Boolean
    On Error Resume Next
    Dim ct As Long
    ct = 0
    ct = c.CellControl.Type
    HasNativeCheckbox = (ct = 2) ' xlTypeCheckbox = 2 in Excel 365/2024
    On Error GoTo 0
End Function

Private Function GetDoneCount(ByVal wsDash As Worksheet) As Long
    Dim r As Long, cnt As Long
    cnt = 0
    For r = 16 To 25
        If Len(Trim$(CStr(wsDash.Cells(r, 7).Value2))) > 0 Then
            If IsCheckedVal(wsDash.Cells(r, 6).Value2) Then cnt = cnt + 1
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
    Dim lastVoc As Long, r As Long, target As String
    target = Trim$(wordText)
    If Len(target) = 0 Then Exit Function
    lastVoc = wsVoc.Cells(wsVoc.Rows.Count, 3).End(xlUp).Row
    If lastVoc < 8 Then Exit Function
    For r = 8 To lastVoc
        If StrComp(Trim$(CStr(wsVoc.Cells(r, 3).Value2)), target, vbTextCompare) = 0 Then
            FindVocabRow = r
            Exit Function
        End If
    Next r
End Function

' =============================================================================
' WORKBOOK INIT, AUTOSAVE & O(1) SPRITE SYNC (<5ms)
' =============================================================================
Public Sub InitTrackerWorkbook()
    On Error Resume Next
    Dim wsH As Worksheet
    Set wsH = GetHistory()
    If Not wsH Is Nothing Then
        If wsH.Visible <> XL_SHEET_VERY_HIDDEN Then wsH.Visible = XL_SHEET_VERY_HIDDEN
    End If
    CleanupAllFX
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
    Next i
    SaveCurrentDayToHistory wsDash
    Application.Calculation = prevCalc
    Application.Calculate
    SyncPetSprite False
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

    Set wsVoc = GetVocab()
    lblRev = GetMsg(27) ' "Dang on"
    lblNew = GetMsg(25) ' "Moi hoc"
    lastVoc = wsVoc.Cells(wsVoc.Rows.Count, 3).End(xlUp).Row
    If lastVoc < 8 Then Exit Function

    revCount = 0
    For r = 8 To lastVoc
        If Len(Trim$(CStr(wsVoc.Cells(r, 3).Value2))) > 0 Then
            If StrComp(Trim$(CStr(wsVoc.Cells(r, 10).Value2)), lblRev, vbTextCompare) = 0 Then
                revCount = revCount + 1
            End If
        End If
    Next r

    If revCount > 0 Then
        AutoPromoteNewWords = 0
        Exit Function
    End If

    promoted = 0
    For r = 8 To lastVoc
        If Len(Trim$(CStr(wsVoc.Cells(r, 3).Value2))) > 0 Then
            If StrComp(Trim$(CStr(wsVoc.Cells(r, 10).Value2)), lblNew, vbTextCompare) = 0 Then
                wsVoc.Cells(r, 10).Value = lblRev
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
    pTxt = Trim$(CStr(wsDash.Cells(rowNum, 9).Value2))
    mTxt = Trim$(CStr(wsDash.Cells(rowNum, 11).Value2))
    isDone = IsCheckedVal(wsDash.Cells(rowNum, 6).Value2)

    foundRow = FindVocabRow(wsVoc, wTxt)
    If foundRow > 0 Then
        Dim prevLvl As String
        prevLvl = Trim$(CStr(wsVoc.Cells(foundRow, 10).Value2))
        If isDone Then
            wsVoc.Cells(foundRow, 10).Value = lblMaster
            If incReviewOnCheck And StrComp(prevLvl, lblMaster, vbTextCompare) <> 0 Then
                wsVoc.Cells(foundRow, 11).Value = CLng(Val(wsVoc.Cells(foundRow, 11).Value2)) + 1
            ElseIf CLng(Val(wsVoc.Cells(foundRow, 11).Value2)) < 1 Then
                wsVoc.Cells(foundRow, 11).Value = 1
            End If
            wsVoc.Cells(foundRow, 15).Value = curDt ' Col O: LastReviewDate -> SRS +14d
        Else
            ' Unchecked on Dashboard -> Muc on = Dang on (Trang thai on formula -> Chua on!)
            wsVoc.Cells(foundRow, 10).Value = lblRev
        End If
    Else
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
            wsDash.Cells(15 + i, 6).Value = IsCheckedVal(buf(1, 4 + (i - 1) * 4 + 1))
            wsDash.Cells(15 + i, 7).Value = CStr(buf(1, 4 + (i - 1) * 4 + 2))
            wsDash.Cells(15 + i, 9).Value = CStr(buf(1, 4 + (i - 1) * 4 + 3))
            wsDash.Cells(15 + i, 11).Value = CStr(buf(1, 4 + (i - 1) * 4 + 4))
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
            End If
        End If
    Next r

    Do While slot < 10
        slot = slot + 1
        wsDash.Cells(15 + slot, 6).Value = False
        wsDash.Cells(15 + slot, 7).Value = ""
        wsDash.Cells(15 + slot, 9).Value = ""
        wsDash.Cells(15 + slot, 11).Value = ""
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

    ' Check partial vs full reroll:
    '   - 0 < doneCnt < targetCnt -> KEEP checked rows intact, refill ONLY unchecked rows!
    '   - doneCnt = 0 OR doneCnt >= targetCnt (100% done -> new round!) -> reroll ALL 10 rows!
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

    ' Collect pools from Kho Tu Vung: Priority A = Dang on, Priority B = Moi hoc, Fallback C = Thuoc long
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

    ' Independent Fisher-Yates shuffle on each priority tier!
    FisherYatesShuffle poolA, nA
    FisherYatesShuffle poolB, nB
    FisherYatesShuffle poolC, nC

    ' Pick unique rows: Pool A (Dang on) first -> Pool B (Moi hoc) -> Pool C (fallback)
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

    ' Guarantee visible refresh on repeated clicks if first word happens to match previous first word
    If (Not isPartial) And cCnt >= 2 Then
        If StrComp(Trim$(CStr(wsVoc.Cells(chosen(1), 3).Value2)), prevFirstWord, vbTextCompare) = 0 Then
            idx = chosen(1): chosen(1) = chosen(2): chosen(2) = idx
        End If
    End If

    ' Write randomized words cleanly into target Dashboard slots (unchecked)
    For i = 1 To needCnt
        r = targetRows(i)
        wsDash.Cells(r, 6).Value = False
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
    Application.Calculate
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
' 1-CLICK SRS QUICK REVIEW (`B30:B35`) & MUC ON DROPDOWN (`Q30:S35`)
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
        Exit Sub
    End If

    If IsDate(wsDash.Range("G8").Value) Then
        curDt = CDate(wsDash.Range("G8").Value)
    Else
        curDt = Date
    End If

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
    If Len(forcedLevel) > 0 Then
        shVocName = GetMsg(31)
        rankN = rowNum - 29
        wsDash.Cells(rowNum, 17).Formula = "=IFERROR(INDEX('" & shVocName & "'!$J$8:$J$250,MATCH(" & CStr(rankN) & ",'" & shVocName & "'!$N$8:$N$250,0)),"""")"
    End If
End Sub

' =============================================================================
' DASHBOARD EVENTS (FORM CHECKBOX 2016-365 + SELECTION + CHANGE!)
' =============================================================================
Public Sub OnDashCheckBoxClick()
    On Error GoTo Cleanup
    If gBusy Then Exit Sub
    Dim wsDash As Worksheet, callerName As String
    Dim cb As CheckBox, linkRng As Range

    Set wsDash = GetDash()
    callerName = CStr(Application.Caller)
    If Len(callerName) = 0 Then Exit Sub
    Set cb = wsDash.CheckBoxes(callerName)
    If cb Is Nothing Then Exit Sub
    If Len(Trim$(cb.LinkedCell)) > 0 Then
        Set linkRng = wsDash.Range(cb.LinkedCell)
    Else
        Set linkRng = cb.TopLeftCell
    End If
    HandleDashChange wsDash, linkRng
Cleanup:
End Sub

Public Sub HandleDashSelectionClick(ByVal wsDash As Worksheet, ByVal Target As Range)
    If gBusy Then Exit Sub
    If Target.CountLarge > 1 Then Exit Sub
    If Intersect(Target, wsDash.Range("F16:F25,B30:B35")) Is Nothing Then Exit Sub
    If HasNativeCheckbox(Target) Then Exit Sub
    HandleLegacyToggleCell wsDash, Target
End Sub

Public Sub HandleDashDoubleClick(ByVal wsDash As Worksheet, ByVal Target As Range, ByRef Cancel As Boolean)
    If gBusy Then Exit Sub
    If Target.CountLarge > 1 Then Exit Sub
    If Intersect(Target, wsDash.Range("F16:F25,B30:B35")) Is Nothing Then Exit Sub
    If HasNativeCheckbox(Target) Then Exit Sub
    Cancel = True
    HandleLegacyToggleCell wsDash, Target
End Sub

Private Sub HandleLegacyToggleCell(ByVal wsDash As Worksheet, ByVal Target As Range)
    Dim prevCalc As Long, curDt As Date, promo As Long
    gBusy = True
    prevCalc = Application.Calculation
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = XL_CALC_MANUAL
    On Error GoTo Cleanup

    If IsDate(wsDash.Range("G8").Value) Then curDt = CDate(wsDash.Range("G8").Value) Else curDt = Date

    If Not Intersect(Target, wsDash.Range("F16:F25")) Is Nothing Then
        CaptureUndo wsDash
        If IsCheckedVal(Target.Value2) Then
            Target.Value = False
            gLastCelebratedDate = 0
        Else
            Target.Value = True
        End If
        SyncOneDashRowToVocab wsDash, Target.Row, curDt, IsCheckedVal(Target.Value2)
        SaveHistorySnapshotOnly wsDash
        promo = 0
        If IsCheckedVal(Target.Value2) Then promo = AutoPromoteNewWords()
        Application.Calculation = prevCalc
        Application.Calculate
        Application.ScreenUpdating = True
        SyncPetSprite True
        If promo > 0 Then ShowToast wsDash, GetMsg(34) & " " & CStr(promo) & " " & GetMsg(35)
    ElseIf Not Intersect(Target, wsDash.Range("B30:B35")) Is Nothing Then
        CompleteSRSRow wsDash, Target.Row, "", promo
        Application.Calculation = prevCalc
        Application.Calculate
        Application.ScreenUpdating = True
        If promo > 0 Then
            ShowToast wsDash, GetMsg(34) & " " & CStr(promo) & " " & GetMsg(35)
        Else
            ShowToast wsDash, GetMsg(29)
        End If
    End If

Cleanup:
    Application.Calculation = prevCalc
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    gBusy = False
End Sub

Public Sub HandleDashChange(ByVal wsDash As Worksheet, ByVal Target As Range)
    If gBusy Then Exit Sub
    Dim prevCalc As Long, curDt As Date, promo As Long
    Dim cel As Range, chosenLvl As String, wTxt As String, foundRow As Long
    Dim wsVoc As Worksheet, anyChecked As Boolean

    If IsDate(wsDash.Range("G8").Value) Then curDt = CDate(wsDash.Range("G8").Value) Else curDt = Date

    ' Case 1: Daily 10-word Checklist (F16:F25) or Daily Target (J8)
    If Not Intersect(Target, wsDash.Range("F16:F25,J8")) Is Nothing Then
        gBusy = True
        prevCalc = Application.Calculation
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        Application.Calculation = XL_CALC_MANUAL
        On Error GoTo Cleanup

        CaptureUndo wsDash
        anyChecked = False
        If Not Intersect(Target, wsDash.Range("F16:F25")) Is Nothing Then
            For Each cel In Intersect(Target, wsDash.Range("F16:F25"))
                If IsCheckedVal(cel.Value2) Then
                    anyChecked = True
                    SyncOneDashRowToVocab wsDash, cel.Row, curDt, True
                Else
                    gLastCelebratedDate = 0
                    SyncOneDashRowToVocab wsDash, cel.Row, curDt, False
                End If
            Next cel
        End If
        SaveHistorySnapshotOnly wsDash
        promo = 0
        If anyChecked Then promo = AutoPromoteNewWords()

        Application.Calculation = prevCalc
        Application.Calculate
        Application.ScreenUpdating = True
        SyncPetSprite True
        If promo > 0 Then ShowToast wsDash, GetMsg(34) & " " & CStr(promo) & " " & GetMsg(35)
        GoTo Cleanup
    End If

    ' Case 2: Hybrid Dropdown OR Manual Word Input in Dashboard Word Col (G16:G25)!
    If Not Intersect(Target, wsDash.Range("G16:G25")) Is Nothing Then
        gBusy = True
        prevCalc = Application.Calculation
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        Application.Calculation = XL_CALC_MANUAL
        On Error GoTo Cleanup

        Set wsVoc = GetVocab()
        For Each cel In Intersect(Target, wsDash.Range("G16:G25"))
            wTxt = Trim$(CStr(cel.Value2))
            If Len(wTxt) = 0 Then
                wsDash.Cells(cel.Row, 6).Value = False
                wsDash.Cells(cel.Row, 9).Value = ""
                wsDash.Cells(cel.Row, 11).Value = ""
            Else
                foundRow = FindVocabRow(wsVoc, wTxt)
                If foundRow > 0 Then
                    ' Auto-fill Phonetic & Meaning straight from Kho Tu Vung!
                    wsDash.Cells(cel.Row, 9).Value = wsVoc.Cells(foundRow, 4).Value2
                    wsDash.Cells(cel.Row, 11).Value = wsVoc.Cells(foundRow, 6).Value2
                    wsDash.Cells(cel.Row, 6).Value = (StrComp(Trim$(CStr(wsVoc.Cells(foundRow, 10).Value2)), GetMsg(24), vbTextCompare) = 0)
                Else
                    ' Brand-new manual word: clear stale phonetic/meaning so user can type freely!
                    wsDash.Cells(cel.Row, 6).Value = False
                    wsDash.Cells(cel.Row, 9).Value = ""
                    wsDash.Cells(cel.Row, 11).Value = ""
                End If
            End If
        Next cel
        SaveHistorySnapshotOnly wsDash
        Application.Calculation = prevCalc
        Application.Calculate
        SyncPetSprite False
        GoTo Cleanup
    End If

    ' Case 3: SRS Quick Review Checkbox (B30:B35)
    If Not Intersect(Target, wsDash.Range("B30:B35")) Is Nothing Then
        gBusy = True
        prevCalc = Application.Calculation
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        Application.Calculation = XL_CALC_MANUAL
        On Error GoTo Cleanup

        promo = 0
        For Each cel In Intersect(Target, wsDash.Range("B30:B35"))
            If IsCheckedVal(cel.Value2) Then
                Dim pTmp As Long
                CompleteSRSRow wsDash, cel.Row, "", pTmp
                promo = promo + pTmp
            End If
        Next cel
        Application.Calculation = prevCalc
        Application.Calculate
        Application.ScreenUpdating = True
        If promo > 0 Then
            ShowToast wsDash, GetMsg(34) & " " & CStr(promo) & " " & GetMsg(35)
        Else
            ShowToast wsDash, GetMsg(29)
        End If
        GoTo Cleanup
    End If

    ' Case 4: SRS Quick Mastery Dropdown (Q30:S35)
    If Not Intersect(Target, wsDash.Range("Q30:S35")) Is Nothing Then
        gBusy = True
        prevCalc = Application.Calculation
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        Application.Calculation = XL_CALC_MANUAL
        On Error GoTo Cleanup

        Set cel = Intersect(Target, wsDash.Range("Q30:S35")).Cells(1, 1)
        chosenLvl = Trim$(CStr(cel.Value2))
        If Len(chosenLvl) > 0 Then
            CompleteSRSRow wsDash, cel.Row, chosenLvl, promo
            Application.Calculation = prevCalc
            Application.Calculate
            Application.ScreenUpdating = True
            If promo > 0 Then
                ShowToast wsDash, GetMsg(34) & " " & CStr(promo) & " " & GetMsg(35)
            Else
                ShowToast wsDash, GetMsg(29)
            End If
        End If
        GoTo Cleanup
    End If

    ' Case 5: Manual change on Dashboard Date cell (G8)
    If Not Intersect(Target, wsDash.Range("G8")) Is Nothing Then
        If IsDate(wsDash.Range("G8").Value) Then
            gBusy = True
            prevCalc = Application.Calculation
            Application.ScreenUpdating = False
            Application.EnableEvents = False
            Application.Calculation = XL_CALC_MANUAL
            On Error GoTo Cleanup

            LoadDayFromHistory wsDash, CDate(wsDash.Range("G8").Value)
            gLastCelebratedDate = 0
            Application.Calculation = prevCalc
            Application.Calculate
            SyncPetSprite False
            GoTo Cleanup
        End If
    End If
    Exit Sub

Cleanup:
    Application.Calculation = prevCalc
    Application.EnableEvents = True
    Application.ScreenUpdating = True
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
    If IsDate(wsDash.Range("G8").Value) Then
        curDt = CDate(wsDash.Range("G8").Value)
    Else
        curDt = Date
    End If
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

    Application.Calculation = prevCalc
    Application.Calculate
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
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    On Error GoTo Cleanup

    SaveHistorySnapshotOnly GetDash()
    Application.Calculate

Cleanup:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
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
    wsSt.Range("G4").Value = GetMsg(28) ' "Ca thang"
    Application.Calculation = prevCalc
    Application.Calculate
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
        m = 12
        y = y - 1
    ElseIf m > 12 Then
        m = 1
        y = y + 1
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
    Application.Calculate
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
' TOP-LEFT CELEBRATION TOAST & LEFT-COLUMN PETALS (ZERO TABLE OVERLAP!)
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
    ' FIXED AT TOP-LEFT CORNER (Cols A-D above Pet Frame on Dashboard) -> NEVER overlaps tables/KPIs!
    If ws Is Nothing Or Len(Trim$(msgText)) = 0 Then Exit Sub
    On Error GoTo SafeExit
    DismissToast

    Dim tW As Single, tH As Single, tL As Single, tT As Single
    If ws.Index = 2 Then
        ' Dashboard top-left plaque zone (Cols B..D, Rows 1..3) right above the pet frame!
        tL = CSng(ws.Range("B1").Left) + 2!
        tT = CSng(ws.Range("B1").Top) + 4!
        tW = CSng(ws.Range("B1:D1").Width) - 4!
        If tW < 180! Then tW = 220!
        tH = 54!
    Else
        ' Other sheets: sleek top-left corner above banner left margin
        tL = CSng(ws.Range("B1").Left) + 2!
        tT = CSng(ws.Range("B1").Top) + 2!
        tW = 320!: tH = 38!
    End If

    Dim toast As Shape
    Set toast = ws.Shapes.AddShape(MSO_ROUNDED_RECT, tL, tT, tW, tH)
    toast.Name = "FX_TOAST"
    toast.Adjustments(1) = 0.28
    toast.Fill.Solid
    toast.Fill.ForeColor.RGB = HexToRgb(GetMsg(26), RGB(255, 214, 227))
    toast.Line.Visible = MSO_TRUE
    toast.Line.ForeColor.RGB = HexToRgb(GetMsg(2), RGB(217, 107, 138))
    toast.Line.Weight = 1.6
    With toast.TextFrame2
        .WordWrap = MSO_TRUE
        .VerticalAnchor = 3
        .MarginLeft = 8: .MarginRight = 8: .MarginTop = 4: .MarginBottom = 4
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
    gToastDue = Now + TimeSerial(0, 0, 4)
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
    fr = Array(1#, 1.11, 0.95, 1.06, 1#)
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
    ' Confines ALL celebration particles neatly to TOP-LEFT & PET FRAME (Cols B..D) -> ZERO overlap over tables!
    If Not IsFXOn() Then Exit Sub
    CleanupParticles ws
    ShowToast ws, toastMsg
    PlayMascotBounce ws, anchorName

    Dim cx As Single, cy As Single, vL As Single, vT As Single, vW As Single, vH As Single
    On Error Resume Next
    vL = CSng(ws.Range("B1").Left) + 4!
    vT = CSng(ws.Range("B1").Top) + 4!
    vW = CSng(ws.Range("B1:D1").Width) - 8!
    vH = CSng(ws.Range("B1:D24").Height) - 10!
    If vW < 120! Then vW = 210!
    If vH < 200! Then vH = 420!

    Dim aShp As Shape
    Set aShp = ws.Shapes(anchorName)
    If Not aShp Is Nothing Then
        cx = aShp.Left + aShp.Width / 2!
        cy = aShp.Top + aShp.Height / 2!
    Else
        cx = vL + vW / 2!: cy = vT + vH * 0.55!
    End If
    On Error GoTo WipeFX

    Const N_BURST As Long = 10
    Const N_FALL As Long = 10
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
        ang = (k - 1) * (6.2831853# / CDbl(N_BURST)) + 0.18#
        spd = 1.9! + CSng(k Mod 3) * 0.8!
        bVx(k) = CSng(Cos(ang) * spd)
        bVy(k) = CSng(Sin(ang) * spd - 0.8!)
        bSz(k) = 8! + CSng(k Mod 3) * 2.5!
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
        fX(k) = vL + 8! + (vW - 22!) * (CSng((k * 37) Mod 83) / 83!)
        fY(k) = vT + 14! + (vH * 0.25!) * (CSng((k * 17) Mod 41) / 41!)
        fVx(k) = 0.6! + CSng(k Mod 3) * 0.35!
        fVy(k) = 4.2! + CSng(k Mod 4) * 1.4!
        Set fShp(k) = ws.Shapes.AddShape(MSO_OVAL, fX(k), fY(k), 9!, 6!)
        fShp(k).Name = "FX_PET_F_" & CStr(k)
        fShp(k).Fill.Solid
        fShp(k).Fill.ForeColor.RGB = CLng(pal(k Mod 6))
        fShp(k).Line.Visible = MSO_FALSE
    Next k
    Application.ScreenUpdating = True

    Dim fr As Long, sc As Single, nx As Single
    For fr = 1 To 22
        sc = CSng(1# - CDbl(fr) / 28#)
        If sc < 0.2! Then sc = 0.2!
        For k = 1 To N_BURST
            nx = bShp(k).Left + bVx(k)
            If nx < vL Then nx = vL
            If nx > vL + vW - bSz(k) Then nx = vL + vW - bSz(k)
            bShp(k).Left = nx
            bShp(k).Top = bShp(k).Top + bVy(k) + CSng(fr) * 0.05!
            bShp(k).Width = bSz(k) * sc
            bShp(k).Height = bSz(k) * sc
        Next k
        For k = 1 To N_FALL
            nx = fX(k) + CSng(Sin(CDbl(k) + CDbl(fr) * 0.4#) * 1.8!)
            If nx < vL + 4! Then nx = vL + 4!
            If nx > vL + vW - 14! Then nx = vL + vW - 14!
            fX(k) = nx
            fY(k) = fY(k) + fVy(k)
            If fY(k) > vT + vH - 16! Then fY(k) = vT + 14!
            fShp(k).Left = fX(k)
            fShp(k).Top = fY(k)
            fShp(k).Rotation = CSng((fr * 16 + k * 24) Mod 360)
        Next k
        WaitSec 0.045
    Next fr

WipeFX:
    CleanupParticles ws
End Sub
