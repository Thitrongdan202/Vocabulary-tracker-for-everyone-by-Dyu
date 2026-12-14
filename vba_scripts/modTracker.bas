Attribute VB_Name = "modTracker"
Option Explicit

' =============================================================================
' Vocabulary Tracker for Everyone by Dyu -- Unified Pro Engine (v4.0)
' Works across ALL 10 templates (01-05 Cats & 06-10 Japanese Dogs)
'   - Strictly 4 visible tabs ONLY (Sheet5 `_History` is xlSheetVeryHidden!)
'   - Native 1-Click Boolean Checkboxes (Excel 365 CellControl + Legacy 1-Click!)
'   - Dual-Sync Auto-Save & Load: `_History` (xlSheetVeryHidden) + `Kho Tu Vung`
'   - 1-Click SRS Quick Review (`B30:B35`) + Quick Mastery Dropdown (`Q30:S35`)
'   - Dynamic Calendar Month/Year/Week Controls (`[Prev Month] [This Month] [Next Month]`)
'   - Zero-flicker performance guard (`ScreenUpdating`/`EnableEvents`/`xlCalculationManual`)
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
    ' Excel 365 / 2024: CellControl.Type = 2 (xlTypeCheckbox) -> native 1-click already toggles!
    ' Legacy Excel (2016/2019/2021): CellControl does not exist -> returns False so SelectionChange handles 1-click!
    On Error Resume Next
    Dim ct As Long
    ct = 0
    ct = c.CellControl.Type
    HasNativeCheckbox = (ct = 2)
    On Error GoTo 0
End Function

Private Function GetDoneCount(ByVal wsDash As Worksheet) As Long
    Dim r As Long, cnt As Long
    cnt = 0
    For r = 16 To 25
        If IsCheckedVal(wsDash.Cells(r, 6).Value2) Then cnt = cnt + 1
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
    SaveCurrentDayToHistory GetDash()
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
' INTERNAL SAVE & LOAD ENGINE (_History xlSheetVeryHidden + Kho Tu Vung)
' =============================================================================
Private Function FindHistoryRow(ByVal wsH As Worksheet, ByVal dtKey As String) As Long
    Dim lastR As Long, r As Long
    lastR = wsH.Cells(wsH.Rows.Count, 1).End(xlUp).Row
    If lastR < 2 Then
        FindHistoryRow = 0
        Exit Function
    End If
    For r = 2 To lastR
        If StrComp(Trim$(CStr(wsH.Cells(r, 1).Value2)), dtKey, vbTextCompare) = 0 Then
            FindHistoryRow = r
            Exit Function
        End If
    Next r
    FindHistoryRow = 0
End Function

Public Sub SaveCurrentDayToHistory(ByVal wsDash As Worksheet)
    Dim wsH As Worksheet, wsVoc As Worksheet
    Dim curDt As Date, dtKey As String
    Dim targetCnt As Long, doneCnt As Long
    Dim rowIdx As Long, i As Long
    Dim buf(1 To 1, 1 To 44) As Variant
    Dim wTxt As String, pTxt As String, mTxt As String, isDone As Boolean
    Dim lastVoc As Long, r As Long, foundRow As Long
    Dim lblMaster As String, lblNew As String

    If IsDate(wsDash.Range("G8").Value) Then
        curDt = CDate(wsDash.Range("G8").Value)
    Else
        curDt = Date
    End If
    dtKey = Format$(curDt, "yyyy-mm-dd")
    targetCnt = GetDailyTarget(wsDash)
    doneCnt = GetDoneCount(wsDash)

    ' 1. Bulk-save snapshot into xlSheetVeryHidden `_History` (1 array write <3ms!)
    Set wsH = GetHistory()
    If Not wsH Is Nothing Then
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
    End If

    ' 2. Sync every non-empty word directly into Sheet 3 (`Kho Tu Vung`) so ALL charts/stats stay live!
    Set wsVoc = GetVocab()
    lblMaster = GetMsg(24) ' Thuoc long
    lblNew = GetMsg(25)    ' Moi hoc
    lastVoc = wsVoc.Cells(wsVoc.Rows.Count, 3).End(xlUp).Row
    If lastVoc < 8 Then lastVoc = 7

    For i = 1 To 10
        wTxt = Trim$(CStr(wsDash.Cells(15 + i, 7).Value2))
        If Len(wTxt) > 0 Then
            pTxt = Trim$(CStr(wsDash.Cells(15 + i, 9).Value2))
            mTxt = Trim$(CStr(wsDash.Cells(15 + i, 11).Value2))
            isDone = IsCheckedVal(wsDash.Cells(15 + i, 6).Value2)
            foundRow = 0
            For r = 8 To lastVoc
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
            ElseIf lastVoc < 250 Then
                ' Auto-append brand new word typed on Dashboard into Kho Tu Vung
                lastVoc = lastVoc + 1
                wsVoc.Cells(lastVoc, 3).Value = wTxt
                wsVoc.Cells(lastVoc, 4).Value = pTxt
                wsVoc.Cells(lastVoc, 5).Value = wsVoc.Cells(8, 5).Value2
                wsVoc.Cells(lastVoc, 6).Value = mTxt
                wsVoc.Cells(lastVoc, 8).Value = wsVoc.Cells(8, 8).Value2
                wsVoc.Cells(lastVoc, 9).Value = curDt
                wsVoc.Cells(lastVoc, 10).Value = IIf(isDone, lblMaster, lblNew)
                wsVoc.Cells(lastVoc, 11).Value = IIf(isDone, 1, 0)
            End If
        End If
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
        ' Fast O(1) restore from `_History`!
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

    ' Fallback: load words whose Ngay hoc = targetDt directly from `Kho Tu Vung`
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
' 1-CLICK SRS QUICK REVIEW (`B30:B35`) & MASTERY DROPDOWN (`Q30:S35`)
' =============================================================================
Private Sub CompleteSRSRow(ByVal wsDash As Worksheet, ByVal rowNum As Long, ByVal forcedLevel As String)
    Dim wsVoc As Worksheet
    Dim wTxt As String, curDt As Date
    Dim lastVoc As Long, r As Long, foundRow As Long
    Dim curLvl As String, newLvl As String, revCnt As Long
    Dim lblMaster As String, lblRev As String, lblNew As String
    Dim shVocName As String, rankN As Long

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
    lastVoc = wsVoc.Cells(wsVoc.Rows.Count, 3).End(xlUp).Row
    If lastVoc < 8 Then lastVoc = 8

    foundRow = 0
    For r = 8 To lastVoc
        If StrComp(Trim$(CStr(wsVoc.Cells(r, 3).Value2)), wTxt, vbTextCompare) = 0 Then
            foundRow = r
            Exit For
        End If
    Next r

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
        wsVoc.Cells(foundRow, 15).Value = curDt ' Col O: LastReviewDate -> shifts Next Review +1/+3/+7/+14!
    End If

    ' Always reset SRS check cell to False & keep Q{rowNum} live formula intact!
    wsDash.Cells(rowNum, 2).Value = False
    If Len(forcedLevel) > 0 Then
        shVocName = GetMsg(31)
        rankN = rowNum - 29
        wsDash.Cells(rowNum, 17).Formula = "=IFERROR(INDEX('" & shVocName & "'!$J$8:$J$250,MATCH(" & CStr(rankN) & ",'" & shVocName & "'!$N$8:$N$250,0)),"""")"
    End If
End Sub

' =============================================================================
' DASHBOARD EVENTS (SINGLE-CLICK EXCEL 365 + LEGACY EXCEL!)
' =============================================================================
Public Sub HandleDashSelectionClick(ByVal wsDash As Worksheet, ByVal Target As Range)
    ' ONLY toggles on legacy Excel without native CellControl checkboxes!
    ' On Excel 365/2024, native CellControl already flips TRUE/FALSE on 1 click and fires Worksheet_Change!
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
    Dim prevCalc As Long
    gBusy = True
    prevCalc = Application.Calculation
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = XL_CALC_MANUAL
    On Error GoTo Cleanup

    If Not Intersect(Target, wsDash.Range("F16:F25")) Is Nothing Then
        CaptureUndo wsDash
        If IsCheckedVal(Target.Value2) Then
            Target.Value = False
            gLastCelebratedDate = 0
        Else
            Target.Value = True
        End If
        SaveCurrentDayToHistory wsDash
        Application.Calculation = prevCalc
        Application.Calculate
        Application.ScreenUpdating = True
        SyncPetSprite True
    ElseIf Not Intersect(Target, wsDash.Range("B30:B35")) Is Nothing Then
        CompleteSRSRow wsDash, Target.Row, ""
        Application.Calculation = prevCalc
        Application.Calculate
        Application.ScreenUpdating = True
        ShowToast wsDash, GetMsg(29)
    End If

Cleanup:
    Application.Calculation = prevCalc
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    gBusy = False
End Sub

Public Sub HandleDashChange(ByVal wsDash As Worksheet, ByVal Target As Range)
    If gBusy Then Exit Sub
    Dim prevCalc As Long
    Dim cel As Range, chosenLvl As String

    ' Case 1: Daily 10-word Checklist (F16:F25) or Daily Target (J8) or Edited Word
    If Not Intersect(Target, wsDash.Range("F16:F25,J8")) Is Nothing Then
        gBusy = True
        prevCalc = Application.Calculation
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        Application.Calculation = XL_CALC_MANUAL
        On Error GoTo Cleanup

        CaptureUndo wsDash
        For Each cel In Intersect(Target, wsDash.Range("F16:F25"))
            If Not IsCheckedVal(cel.Value2) Then gLastCelebratedDate = 0
        Next cel
        SaveCurrentDayToHistory wsDash
        Application.Calculation = prevCalc
        Application.Calculate
        Application.ScreenUpdating = True
        SyncPetSprite True
        GoTo Cleanup
    End If

    ' Case 2: SRS Quick Review Checkbox (B30:B35)
    If Not Intersect(Target, wsDash.Range("B30:B35")) Is Nothing Then
        gBusy = True
        prevCalc = Application.Calculation
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        Application.Calculation = XL_CALC_MANUAL
        On Error GoTo Cleanup

        For Each cel In Intersect(Target, wsDash.Range("B30:B35"))
            If IsCheckedVal(cel.Value2) Then
                CompleteSRSRow wsDash, cel.Row, ""
            End If
        Next cel
        Application.Calculation = prevCalc
        Application.Calculate
        Application.ScreenUpdating = True
        ShowToast wsDash, GetMsg(29)
        GoTo Cleanup
    End If

    ' Case 3: SRS Quick Mastery Dropdown (Q30:S35)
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
            CompleteSRSRow wsDash, cel.Row, chosenLvl
            Application.Calculation = prevCalc
            Application.Calculate
            Application.ScreenUpdating = True
            ShowToast wsDash, GetMsg(29)
        End If
        GoTo Cleanup
    End If

    ' Case 4: User manually changed Dashboard Date cell (G8)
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

    ' 1. Auto-save current Dashboard day cleanly before leaving
    SaveCurrentDayToHistory wsDash
    ' 2. Switch Date & load target day from _History (or Kho Tu Vung fallback)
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
    Dim prevCalc As Long
    gBusy = True
    prevCalc = Application.Calculation
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    On Error GoTo Cleanup

    SaveCurrentDayToHistory GetDash()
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

    SaveCurrentDayToHistory GetDash()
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

    SaveCurrentDayToHistory GetDash()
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
