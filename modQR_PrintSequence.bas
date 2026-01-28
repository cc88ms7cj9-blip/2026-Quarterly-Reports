Option Explicit

Public gQR_LastStep As String

'=========================================================
' modQR_PrintSequence
'
' PURPOSE:
'   - Build the Cover -> Peer -> Perf -> Last sequence
'   - Update cover named cells (OfficialPlanName, AsOfDateText)
'   - Refresh Peer/Perf tables from a source YCharts table
'   - Export each plan's 4-sheet package to PDF
'
' ENTRY POINT:
'   - QM_PrintPlanSequence_Main
'   - QM_PrintPlanSequence_SinglePlan
'
' ASSUMPTIONS:
'   - A plan list exists in t02_Plans on sheet 02_Plans.
'   - A YCharts table exists somewhere in the workbook with
'     the columns used by Peer/Perf. This macro searches for
'     a table that matches required headers.
'   - If template sheets are missing, they will be created
'     with baseline formatting and headers based on the
'     YCharts column layout.
'=========================================================

Private Const SH_PLANS As String = "02_Plans"
Private Const TBL_PLANS As String = "t02_Plans"

Private Const SH_COVER As String = "cover"
Private Const SH_PEER As String = "peer"
Private Const SH_PERF As String = "perf"
Private Const SH_LAST As String = "last"
Private Const SH_SAMPLE_PEER As String = "Sample_Peer"
Private Const SH_SAMPLE_PERF As String = "Sample_Perf"

Private Const NR_OFFICIAL_PLAN_NAME As String = "OfficialPlanName"
Private Const NR_ASOF_DATE_TEXT As String = "AsOfDateText"
Private Const NR_REPORT_PLAN_ID As String = "ReportPlanID"
Private Const NR_LONG_DATE As String = "LongDate"

Private Const BTN_PRINT_ONE As String = "btnPrintOnePlan"
Private Const BTN_PRINT_ALL As String = "btnPrintAllPlans"

Private Const OUTPUT_FOLDER As String = ""
Private Const FILE_DATE_FALLBACK As String = "AsOf_Unknown"

Private Const HDR_PLAN_NAME_CELL_DEFAULT As String = "I1"
Private Const HDR_PLAN_NAME_CELL_PERF As String = "H1"
Private Const HDR_ASOF_DATE_CELL As String = "A2"

'---------------------------------------------------------
' PUBLIC ENTRY MACRO
'---------------------------------------------------------
Public Sub QM_PrintPlanSequence_Main()
    QR_RunPlanSequence vbNullString
End Sub

Public Sub QM_PrintPlanSequence_SinglePlan()
    Dim planId As String
    planId = Trim$(InputBox("Enter PlanID to export:", "Export Single Plan"))
    If Len(planId) = 0 Then
        Exit Sub
    End If

    QR_RunPlanSequence planId
End Sub

Public Sub QM_RecreateButtons()
    Dim ws As Worksheet
    Set ws = QR_GetSheet(SH_COVER, False)
    If ws Is Nothing Then
        Set ws = ActiveSheet
    End If

    QR_RecreateButtonsOnSheet ws
End Sub

Public Sub QM_SortPlanDataByOrder()
    Dim wsPlans As Worksheet
    Dim loPlans As ListObject
    QR_GetPlanList wsPlans, loPlans

    If loPlans Is Nothing Then
        MsgBox "No ListObject found on '" & SH_PLANS & "'. Expected table name '" & TBL_PLANS & "'.", vbCritical
        Exit Sub
    End If

    QR_SortPlansTable loPlans
End Sub

Private Sub QR_RunPlanSequence(ByVal targetPlanId As String)
    On Error GoTo Fail

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False

    Dim wsPlans As Worksheet
    Dim loPlans As ListObject
    QR_ResolvePlansTable wsPlans, loPlans

    If loPlans.DataBodyRange Is Nothing Then
        MsgBox "'" & TBL_PLANS & "' has no data rows.", vbExclamation
        GoTo CleanExit
    End If

    Dim cPlanID As Long
    cPlanID = QR_FindCol(loPlans, Array("PlanID", "Plan Id", "Plan"))
    If cPlanID = 0 Then
        MsgBox "Could not find PlanID column in '" & TBL_PLANS & "'.", vbCritical
        GoTo CleanExit
    End If

    Dim cPlanName As Long
    cPlanName = QR_FindCol(loPlans, Array("Official Plan Name", "OfficialPlanName", "PlanName", "OfficialName", "Name"))

    Dim cAsOf As Long
    cAsOf = QR_FindCol(loPlans, Array("AsOf", "As Of", "As_Of", "As Of Date"))

    Dim peerSource As ListObject
    Dim perfSource As ListObject
    Set peerSource = loPlans
    Set perfSource = loPlans

    If Not QR_TableHasHeaders(peerSource, Array("FundName_Display", "Ticker", "MarketValue", "Rank_1Yr")) Then
        MsgBox "'" & TBL_PLANS & "' is missing columns required for Peer output.", vbCritical
        GoTo CleanExit
    End If

    If Not QR_TableHasHeaders(perfSource, Array("FundName_Display", "Ticker", "Return_1Yr", "Return_3Yr")) Then
        MsgBox "'" & TBL_PLANS & "' is missing columns required for Perf output.", vbCritical
        GoTo CleanExit
    End If

    Dim wsCover As Worksheet
    Dim wsPeer As Worksheet
    Dim wsPerf As Worksheet
    Dim wsLast As Worksheet
    Dim wsSamplePeer As Worksheet
    Dim wsSamplePerf As Worksheet

    Set wsCover = QR_GetOrCreateSheet(SH_COVER)
    Set wsPeer = QR_GetOrCreateSheet(SH_PEER)
    Set wsPerf = QR_GetOrCreateSheet(SH_PERF)
    Set wsLast = QR_GetOrCreateSheet(SH_LAST)
    Set wsSamplePeer = QR_GetSheet(SH_SAMPLE_PEER, False)
    Set wsSamplePerf = QR_GetSheet(SH_SAMPLE_PERF, False)

    QR_PositionSheetBetween wsPeer, wsCover, wsLast
    QR_PositionSheetBetween wsPerf, wsPeer, wsLast
    QR_EnsureSheetOrder wsCover, wsPeer, wsPerf, wsLast

    QR_EnsureTemplates wsCover, wsPeer, wsPerf, wsLast
    If Not wsSamplePeer Is Nothing Then
        QR_ApplySampleFormatting wsPeer, wsSamplePeer
    End If
    If Not wsSamplePerf Is Nothing Then
        QR_ApplySampleFormatting wsPerf, wsSamplePerf
    End If
    QR_EnsurePerfHeaderLayout wsPerf

    Dim outFolder As String
    outFolder = QR_GetOutputFolder()
    If Len(outFolder) = 0 Then
        GoTo CleanExit
    End If

    Dim arr As Variant
    arr = loPlans.DataBodyRange.Value2

    Dim planMap As Object
    Set planMap = CreateObject("Scripting.Dictionary")

    Dim i As Long
    For i = 1 To UBound(arr, 1)
        Dim planId As String
        planId = Trim$(CStr(arr(i, cPlanID)))
        If Len(planId) = 0 Then GoTo NextPlan

        Dim planName As String
        If cPlanName > 0 Then planName = Trim$(CStr(arr(i, cPlanName))) Else planName = ""

        Dim asOfValue As Variant
        If cAsOf > 0 Then asOfValue = arr(i, cAsOf) Else asOfValue = Empty
        If Not planMap.Exists(planId) Then
            planMap.Add planId, Array(planName, asOfValue)
        End If

NextPlan:
    Next i

    Dim key As Variant
    If Len(targetPlanId) > 0 Then
        Dim matchKey As String
        Dim matchData As Variant
        If Not QR_TryGetPlanData(planMap, targetPlanId, matchKey, matchData) Then
            MsgBox "PlanID not found: " & targetPlanId, vbExclamation
            GoTo CleanExit
        End If
        QR_ProcessOnePlan matchKey, matchData, wsCover, wsPeer, wsPerf, wsLast, peerSource, perfSource, outFolder
    Else
        For Each key In planMap.Keys
            QR_ProcessOnePlan CStr(key), planMap(key), wsCover, wsPeer, wsPerf, wsLast, peerSource, perfSource, outFolder
        Next key
    End If

    MsgBox "Print sequence completed and PDFs exported.", vbInformation

CleanExit:
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Exit Sub

Fail:
    MsgBox "FAILED at step: " & gQR_LastStep & vbCrLf & Err.Source & " - " & Err.Description, vbCritical
    Resume CleanExit
End Sub

'---------------------------------------------------------
' Header cell helpers
'---------------------------------------------------------
Private Sub QR_UpdateHeaderCells(ByVal ws As Worksheet, ByVal planName As String, ByVal asOfText As String)
    If ws Is Nothing Then
        Exit Sub
    End If

    Dim planNameCell As Range
    Set planNameCell = QR_TryGetRange(ws, QR_GetPlanNameCell(ws))
    If planNameCell Is Nothing Then
        Exit Sub
    End If

    If Len(Trim$(planName)) > 0 Then
        planNameCell.Value = planName
    Else
        planNameCell.Value = vbNullString
    End If

    Dim asOfCell As Range
    Set asOfCell = QR_TryGetRange(ws, HDR_ASOF_DATE_CELL)
    If Not asOfCell Is Nothing Then
        asOfCell.Value = asOfText
    End If
End Sub

Private Function QR_GetPlanNameCell(ByVal ws As Worksheet) As String
    If LCase$(ws.Name) = LCase$(SH_PERF) Then
        QR_GetPlanNameCell = HDR_PLAN_NAME_CELL_PERF
    Else
        QR_GetPlanNameCell = HDR_PLAN_NAME_CELL_DEFAULT
    End If
End Function

Private Function QR_TryGetPlanData(ByVal planMap As Object, ByVal planId As String, ByRef matchKey As String, ByRef planData As Variant) As Boolean
    Dim key As Variant
    For Each key In planMap.Keys
        If StrComp(CStr(key), planId, vbTextCompare) = 0 Then
            matchKey = CStr(key)
            planData = planMap(key)
            QR_TryGetPlanData = True
            Exit Function
        End If
    Next key
End Function

Private Sub QR_ProcessOnePlan(ByVal planId As String, ByVal planData As Variant, ByVal wsCover As Worksheet, ByVal wsPeer As Worksheet, ByVal wsPerf As Worksheet, ByVal wsLast As Worksheet, ByVal peerSource As ListObject, ByVal perfSource As ListObject, ByVal outFolder As String)
    Dim planName As String
    planName = CStr(planData(0))

    Dim asOfValue As Variant
    asOfValue = planData(1)

    Dim asOfText As String
    asOfText = QR_FormatAsOfDateDisplay(asOfValue)
    QR_UpdateCover wsCover, planName, asOfText
    QR_UpdateHeaderCells wsPeer, planName, asOfText
    QR_UpdateHeaderCells wsPerf, planName, asOfText

    Dim matchCount As Long
    Dim rowIndexes As Variant
    rowIndexes = QR_GetPlanRowIndexes(peerSource, planId, matchCount)

    QR_RefreshTargetTable wsPeer, peerSource, planId, planName, rowIndexes, matchCount
    QR_RefreshTargetTable wsPerf, perfSource, planId, planName, rowIndexes, matchCount

    If matchCount = 0 Then
        Exit Sub
    End If

    QR_ApplyPageSetup wsCover, False
    QR_ApplyPageSetup wsPeer, True
    QR_ApplyPageSetup wsPerf, True
    QR_ApplyPageSetup wsLast, False
    QR_SyncPeerPerfLayout wsPeer, wsPerf

    QR_ExportPlanPackage outFolder, planId, planName, asOfValue, wsCover, wsPeer, wsPerf, wsLast
End Sub

Private Sub QR_SyncPeerPerfLayout(ByVal wsPeer As Worksheet, ByVal wsPerf As Worksheet)
    If wsPeer Is Nothing Or wsPerf Is Nothing Then
        Exit Sub
    End If

    wsPerf.Columns("A").ColumnWidth = wsPeer.Columns("A").ColumnWidth
    wsPerf.Columns("C").ColumnWidth = wsPeer.Columns("B").ColumnWidth
    wsPerf.Columns("D").ColumnWidth = wsPeer.Columns("E").ColumnWidth
    wsPerf.Columns("E").ColumnWidth = wsPeer.Columns("F").ColumnWidth
    wsPerf.Columns("F").ColumnWidth = wsPeer.Columns("G").ColumnWidth
    wsPerf.Columns("G").ColumnWidth = wsPeer.Columns("H").ColumnWidth
    wsPerf.Columns("H").ColumnWidth = wsPeer.Columns("I").ColumnWidth

    wsPerf.Columns("B").ColumnWidth = 22
    wsPerf.Columns("B").ShrinkToFit = True

    Dim r As Long
    For r = 1 To 5
        wsPerf.Rows(r).RowHeight = wsPeer.Rows(r).RowHeight
    Next r

    With wsPeer.PageSetup
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
    End With

    With wsPerf.PageSetup
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .LeftMargin = wsPeer.PageSetup.LeftMargin
        .RightMargin = wsPeer.PageSetup.RightMargin
        .TopMargin = wsPeer.PageSetup.TopMargin
        .BottomMargin = wsPeer.PageSetup.BottomMargin
        .HeaderMargin = wsPeer.PageSetup.HeaderMargin
        .FooterMargin = wsPeer.PageSetup.FooterMargin
        .CenterHorizontally = wsPeer.PageSetup.CenterHorizontally
        .CenterVertically = wsPeer.PageSetup.CenterVertically
    End With
End Sub

Private Sub QR_SetPrintAreas(ByVal wsCover As Worksheet, ByVal wsPeer As Worksheet, ByVal wsPerf As Worksheet, ByVal wsLast As Worksheet)
    If Not wsCover Is Nothing Then
        QR_SetPrintAreaCover wsCover
    End If
    If Not wsPeer Is Nothing Then
        QR_SetPrintAreaFromHeader wsPeer
    End If
    If Not wsPerf Is Nothing Then
        QR_SetPrintAreaFromHeader wsPerf
    End If
    If Not wsLast Is Nothing Then
        QR_SetPrintAreaLast wsLast
    End If
End Sub

Private Sub QR_SetPrintAreaCover(ByVal ws As Worksheet)
    Dim lastCell As Range
    On Error Resume Next
    Set lastCell = ws.Cells.Find(What:="*", LookIn:=xlValues, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    On Error GoTo 0
    If lastCell Is Nothing Then
        Exit Sub
    End If
    QR_TrySetPrintArea ws, "$A$1:$" & Split(lastCell.Address, "$")(1) & "$" & lastCell.Row
End Sub

Private Sub QR_SetPrintAreaFromHeader(ByVal ws As Worksheet)
    Dim headerRow As Long
    headerRow = QR_FindHeaderRow(ws, Array("Ticker"))
    Dim lastCol As Long
    If headerRow > 0 Then
        lastCol = ws.Cells(headerRow, ws.Columns.Count).End(xlToLeft).Column
    Else
        lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    End If
    If lastCol = 0 Then
        Exit Sub
    End If
    Dim lastRow As Long
    lastRow = QR_FindLastRow(ws, lastCol)
    Dim lastColLetter As String
    lastColLetter = Split(ws.Cells(1, lastCol).Address(True, False), "$")(0)
    QR_TrySetPrintArea ws, "$A$1:$" & lastColLetter & "$" & lastRow
End Sub

Private Sub QR_SetPrintAreaLast(ByVal ws As Worksheet)
    QR_TrySetPrintArea ws, "$A$1:$M$29"
End Sub

Private Function QR_GetNamedPrintArea(ByVal ws As Worksheet) As String
    Dim nm As Name
    On Error Resume Next
    Set nm = ws.Names("Print_Area")
    On Error GoTo 0
    If Not nm Is Nothing Then
        On Error Resume Next
        QR_GetNamedPrintArea = nm.RefersToRange.Address
        On Error GoTo 0
        If Len(QR_GetNamedPrintArea) > 0 Then
            Exit Function
        End If
    End If

    On Error Resume Next
    Set nm = ws.Parent.Names("Print_Area")
    On Error GoTo 0
    If Not nm Is Nothing Then
        On Error Resume Next
        QR_GetNamedPrintArea = nm.RefersToRange.Address
        On Error GoTo 0
    End If
End Function

Private Sub QR_PrepareLastForPrint(ByVal wsLast As Worksheet)
    If wsLast Is Nothing Then
        Exit Sub
    End If

    wsLast.ResetAllPageBreaks

    With wsLast.PageSetup
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .CenterHorizontally = True
        .CenterVertically = False
        .PrintTitleRows = vbNullString
        .PrintArea = "$A$1:$M$29"
    End With
    Debug.Print "last PrintArea=" & wsLast.PageSetup.PrintArea
End Sub

Private Function QR_LastRowAM(ByVal ws As Worksheet) As Long
    Dim lastCell As Range
    Set lastCell = ws.Range("A:M").Find(What:="*", LookIn:=xlFormulas, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    If lastCell Is Nothing Then
        QR_LastRowAM = 1
    Else
        QR_LastRowAM = lastCell.Row
    End If
End Function

Private Sub QR_TrySetPrintArea(ByVal ws As Worksheet, ByVal areaAddress As String)
    If ws Is Nothing Then
        Exit Sub
    End If
    If Len(Trim$(areaAddress)) = 0 Then
        Exit Sub
    End If

    On Error Resume Next
    ws.PageSetup.PrintArea = areaAddress
    On Error GoTo 0
End Sub

Public Function QR_SafeRange(ByVal ws As Worksheet, ByVal addr As String, Optional ByVal stepName As String = "") As Range
    On Error GoTo Fail
    If Len(stepName) > 0 Then
        gQR_LastStep = stepName
    End If
    Set QR_SafeRange = ws.Range(addr)
    Exit Function
Fail:
    Err.Raise vbObjectError + 701, "QR_SafeRange", "Range failed. Step=" & gQR_LastStep & " Sheet=" & ws.Name & " Addr=" & addr & " Err=" & Err.Number & " " & Err.Description
End Function

Public Function QR_SafeRect(ByVal ws As Worksheet, ByVal r1 As Long, ByVal c1 As Long, ByVal r2 As Long, ByVal c2 As Long, Optional ByVal stepName As String = "") As Range
    If r1 < 1 Then r1 = 1
    If c1 < 1 Then c1 = 1
    If r2 < r1 Then r2 = r1
    If c2 < c1 Then c2 = c1
    Set QR_SafeRect = QR_SafeRange(ws, ws.Cells(r1, c1).Address & ":" & ws.Cells(r2, c2).Address, stepName)
End Function

Private Function QR_FindLastRow(ByVal ws As Worksheet, ByVal lastCol As Long) As Long
    Dim searchRange As Range
    Set searchRange = ws.Range(ws.Cells(1, 1), ws.Cells(ws.Rows.Count, lastCol))
    Dim lastCell As Range
    Set lastCell = searchRange.Find(What:="*", LookIn:=xlValues, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    If lastCell Is Nothing Then
        QR_FindLastRow = 1
    Else
        QR_FindLastRow = lastCell.Row
    End If
End Function

Private Function QR_TryGetRange(ByVal ws As Worksheet, ByVal addressText As String) As Range
    On Error GoTo CleanFail
    Dim originalAddr As String
    originalAddr = addressText

    Dim cleanAddr As String
    cleanAddr = Replace$(originalAddr, "'", "")
    If InStr(cleanAddr, "!") > 0 Then
        cleanAddr = Mid$(cleanAddr, InStrRev(cleanAddr, "!") + 1)
    End If
    If InStr(cleanAddr, ",") > 0 Then
        cleanAddr = Split(cleanAddr, ",")(0)
    End If
    cleanAddr = Trim$(cleanAddr)
    If Len(cleanAddr) = 0 Then
        Err.Raise vbObjectError + 702, "QR_TryGetRange", "TryGetRange failed. Sheet=" & ws.Name & " OriginalAddr='" & originalAddr & "' CleanAddr is blank."
    End If

    Set QR_TryGetRange = QR_SafeRange(ws, cleanAddr, "TryGetRange")
    Exit Function
CleanFail:
    Err.Raise vbObjectError + 703, "QR_TryGetRange", "TryGetRange failed. Sheet=" & ws.Name & " OriginalAddr='" & originalAddr & "' CleanAddr='" & cleanAddr & "' Err=" & Err.Number & " " & Err.Description
End Function

'---------------------------------------------------------
' Cover helpers
'---------------------------------------------------------
Private Sub QR_UpdateCover(ByVal wsCover As Worksheet, ByVal planName As String, ByVal asOfText As String)
    If wsCover Is Nothing Then
        Exit Sub
    End If

    Dim planCell As Range
    Dim dateCell As Range
    Set planCell = QR_TryGetRange(wsCover, "A8")
    Set dateCell = QR_TryGetRange(wsCover, "A12")

    If Not planCell Is Nothing Then
        planCell.Value = planName
    End If

    If Not dateCell Is Nothing Then
        dateCell.Value = asOfText
    End If

    If Not planCell Is Nothing Then
        QR_EnsureName wsCover.Parent, NR_OFFICIAL_PLAN_NAME, planCell
    End If
    If Not dateCell Is Nothing Then
        QR_EnsureName wsCover.Parent, NR_ASOF_DATE_TEXT, dateCell
        QR_EnsureName wsCover.Parent, NR_LONG_DATE, dateCell
    End If
End Sub

'---------------------------------------------------------
' Template creation
'---------------------------------------------------------
Private Sub QR_EnsureTemplates(ByVal wsCover As Worksheet, ByVal wsPeer As Worksheet, ByVal wsPerf As Worksheet, ByVal wsLast As Worksheet)
    If wsCover.UsedRange.Count = 1 And Len(Trim$(CStr(wsCover.Range("A1").Value))) = 0 Then
        QR_BuildCoverTemplate wsCover
    End If

    If wsPeer.ListObjects.Count = 0 And QR_IsSheetBlank(wsPeer) Then
        QR_BuildPeerTemplate wsPeer
    End If

    If wsPerf.ListObjects.Count = 0 And QR_IsSheetBlank(wsPerf) Then
        QR_BuildPerfTemplate wsPerf
    End If

    If wsLast.UsedRange.Count = 1 And Len(Trim$(CStr(wsLast.Range("A1").Value))) = 0 Then
        QR_BuildLastTemplate wsLast
    End If
End Sub

Private Sub QR_BuildCoverTemplate(ByVal ws As Worksheet)
    ws.Cells.Clear

    ws.Range("A1").Value = "FIRST PACIFIC FINANCIAL"
    ws.Range("A1").Font.Name = "Times New Roman"
    ws.Range("A1").Font.Size = 28
    ws.Range("A1").Font.Bold = True

    ws.Range("A8").Value = "Sample 401(k) Plan"
    ws.Range("A8").Font.Name = "Times New Roman"
    ws.Range("A8").Font.Size = 20
    ws.Range("A8").Font.Bold = True

    ws.Range("A12").Value = "September 30, 2025"
    ws.Range("A12").Font.Name = "Times New Roman"
    ws.Range("A12").Font.Size = 18

    ws.Range("A30").Value = "Source: YCharts"
    ws.Range("A30").Font.Name = "Times New Roman"
    ws.Range("A30").Font.Size = 10

    QR_DefineName ws.Parent, NR_OFFICIAL_PLAN_NAME, ws.Range("A8")
    QR_DefineName ws.Parent, NR_ASOF_DATE_TEXT, ws.Range("A12")
    QR_DefineName ws.Parent, NR_LONG_DATE, ws.Range("A12")

    ws.PageSetup.Orientation = xlLandscape
    ws.PageSetup.CenterHorizontally = True
    ws.PageSetup.CenterVertically = True
End Sub

Private Sub QR_BuildPeerTemplate(ByVal ws As Worksheet)
    ws.Cells.Clear

    Dim headers As Variant
    headers = Array( _
        "FundName_Display", "Ticker", "MarketValue", "% OF TOTAL ASSETS", _
        "Rank_1Yr", "Rank_3Yr", "Rank_5Yr", "Rank_10Yr", "ExpenseRatio")

    QR_BuildTable ws, "PeerTable", headers
    QR_ApplyHeaderStyle ws.ListObjects(1)
End Sub

Private Sub QR_BuildPerfTemplate(ByVal ws As Worksheet)
    ws.Cells.Clear

    Dim headers As Variant
    headers = Array( _
        "FundName_Display", "Category", "Ticker", _
        "Return_1Yr", "Return_3Yr", "Return_5Yr", "Return_10Yr", "StdDev_5Yr")

    QR_BuildTable ws, "PerfTable", headers
    QR_ApplyHeaderStyle ws.ListObjects(1)
End Sub

Private Sub QR_BuildLastTemplate(ByVal ws As Worksheet)
    ws.Cells.Clear
    ws.Range("A1").Value = "Notes:"
    ws.Range("A1").Font.Bold = True
    ws.Range("A3").Value = "Provide disclosure text here."
    ws.Columns("A").ColumnWidth = 120
    ws.PageSetup.Orientation = xlLandscape
End Sub

Private Sub QR_BuildTable(ByVal ws As Worksheet, ByVal tableName As String, ByVal headers As Variant)
    Dim colCount As Long
    colCount = UBound(headers) - LBound(headers) + 1

    ws.Range("A1").Resize(1, colCount).Value = headers
    Dim lo As ListObject
    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1").Resize(2, colCount), , xlYes)
    lo.Name = tableName
    lo.TableStyle = "TableStyleLight9"
End Sub

Private Sub QR_ApplyHeaderStyle(ByVal lo As ListObject)
    lo.HeaderRowRange.Font.Bold = True
    lo.HeaderRowRange.Interior.Color = RGB(200, 220, 240)
    lo.Range.Columns.AutoFit
End Sub

'---------------------------------------------------------
' Peer/Perf helpers
'---------------------------------------------------------
Private Sub QR_RefreshTargetTable(ByVal wsTarget As Worksheet, ByVal loSource As ListObject, ByVal planId As String, ByVal planName As String, Optional ByRef rowIndexes As Variant, Optional ByVal matchCount As Long = -1)
    Dim loTarget As ListObject
    Dim targetCols As Long
    Dim targetHeaders As Variant
    Dim headerRow As Long
    Dim targetDataStart As Long
    Dim targetLastRow As Long
    Dim targetTickerCol As Long
    Dim useReturnMetrics As Boolean

    If wsTarget.ListObjects.Count > 0 Then
        Set loTarget = wsTarget.ListObjects(1)
        targetCols = loTarget.ListColumns.Count
        targetHeaders = loTarget.HeaderRowRange.Value2
        targetDataStart = loTarget.HeaderRowRange.Row + 1
        targetLastRow = loTarget.Range.Rows(loTarget.Range.Rows.Count).Row
    Else
        headerRow = QR_FindHeaderRow(wsTarget, Array("Ticker", "FundName_Display", "Fund Name"))
        If headerRow = 0 Then
            MsgBox "No table/header row found on '" & wsTarget.Name & "'. Expected headers like Ticker/Fund Name.", vbCritical
            Exit Sub
        End If
        targetCols = wsTarget.Cells(headerRow, wsTarget.Columns.Count).End(xlToLeft).Column
        targetHeaders = wsTarget.Range(wsTarget.Cells(headerRow, 1), wsTarget.Cells(headerRow, targetCols)).Value2
        targetDataStart = headerRow + 1
        If LCase$(wsTarget.Name) = LCase$(SH_PEER) Then
            targetDataStart = headerRow + 2
        ElseIf LCase$(wsTarget.Name) = LCase$(SH_PERF) Then
            targetDataStart = headerRow + 2
        End If
        targetLastRow = wsTarget.Cells(wsTarget.Rows.Count, 1).End(xlUp).Row
        targetTickerCol = QR_FindHeaderIndex(targetHeaders, "Ticker")
    End If

    Dim srcHeaders As Variant
    srcHeaders = loSource.HeaderRowRange.Value2

    Dim srcMap As Object
    Set srcMap = CreateObject("Scripting.Dictionary")

    Dim c As Long
    For c = 1 To loSource.ListColumns.Count
        srcMap(QR_Norm(srcHeaders(1, c))) = c
    Next c

    Dim filterCol As Long
    Dim usePlanName As Boolean

    filterCol = QR_FindCol(loSource, Array("PlanID", "Plan Id", "Plan"))
    usePlanName = False
    If filterCol = 0 Then
        Err.Raise vbObjectError + 916, , "Source table '" & loSource.Name & "' is missing PlanID for filtering."
    End If

    Dim data As Variant
    data = loSource.DataBodyRange.Value2

    If matchCount < 0 Then
        rowIndexes = QR_GetPlanRowIndexes(loSource, planId, matchCount)
    End If

    If matchCount = 0 Then
        MsgBox "No rows found for PlanID: " & planId, vbExclamation
        If Not loTarget Is Nothing Then
            If Not loTarget.DataBodyRange Is Nothing Then
                loTarget.DataBodyRange.ClearContents
            End If
            Exit Sub
        End If
        If headerRow > 0 Then
            If LCase$(wsTarget.Name) = LCase$(SH_PEER) Then
                QR_ClearPeerBodyContents wsTarget
            Else
                QR_ClearRangeData wsTarget, targetDataStart, targetCols
            End If
        End If
        Exit Sub
    End If

    useReturnMetrics = QR_DetermineReturnMetrics(wsTarget, targetHeaders, targetCols, srcMap)

    Dim outArr() As Variant
    ReDim outArr(1 To matchCount, 1 To targetCols)
    Dim outputTickers As Object
    Set outputTickers = CreateObject("Scripting.Dictionary")

    Dim outR As Long
    outR = 0
    Dim idx As Long
    For idx = LBound(rowIndexes) To UBound(rowIndexes)
        Dim sourceRow As Long
        sourceRow = rowIndexes(idx)
        If sourceRow <= 0 Then
            GoTo NextRowIndex
        End If
        outR = outR + 1
        For c = 1 To targetCols
            Dim key As String
            key = QR_MapHeaderToSourceKey(CStr(targetHeaders(1, c)), useReturnMetrics)
            If Len(key) > 0 And srcMap.Exists(QR_Norm(key)) Then
                outArr(outR, c) = QR_CleanZeroValue(key, data(sourceRow, srcMap(QR_Norm(key))))
            Else
                outArr(outR, c) = vbNullString
            End If
        Next c
        QR_RecordOutputTicker outputTickers, data, sourceRow, srcMap
NextRowIndex:
    Next idx

    If Not loTarget Is Nothing Then
        loTarget.Resize loTarget.Range.Resize(outR + 1, targetCols)
        loTarget.DataBodyRange.Value2 = outArr
        QR_FormatOutputRange wsTarget, loTarget.DataBodyRange.Row, outR, targetCols, targetHeaders, useReturnMetrics
        QR_EnsureOutputCount planId, data, filterCol, matchCount, srcMap, outputTickers, outR
        Exit Sub
    End If

    If targetTickerCol > 0 Then
        Dim outputFundCount As Long
        If LCase$(wsTarget.Name) = LCase$(SH_PEER) Then
            QR_ClearPeerBodyContents wsTarget
        Else
            QR_ClearRangeData wsTarget, targetDataStart, targetCols
        End If
        QR_RebuildRowsWithCategories wsTarget, targetDataStart, targetCols, targetHeaders, data, srcMap, useReturnMetrics, rowIndexes, outputFundCount, outputTickers
        QR_EnsureOutputCount planId, data, filterCol, matchCount, srcMap, outputTickers, outputFundCount
        Exit Sub
    End If

    If LCase$(wsTarget.Name) = LCase$(SH_PEER) Then
        QR_ClearPeerBodyContents wsTarget
    Else
        QR_ClearRangeData wsTarget, targetDataStart, targetCols
    End If
    wsTarget.Cells(targetDataStart, 1).Resize(outR, targetCols).Value2 = outArr
    QR_FormatOutputRange wsTarget, targetDataStart, outR, targetCols, targetHeaders, useReturnMetrics
    QR_EnsureOutputCount planId, data, filterCol, matchCount, srcMap, outputTickers, outR
End Sub

Private Function QR_DetermineReturnMetrics(ByVal wsTarget As Worksheet, ByVal targetHeaders As Variant, ByVal targetCols As Long, ByVal srcMap As Object) As Boolean
    If LCase$(wsTarget.Name) = LCase$(SH_PEER) Then
        QR_DetermineReturnMetrics = False
        Exit Function
    End If

    If LCase$(wsTarget.Name) = LCase$(SH_PERF) Then
        QR_DetermineReturnMetrics = True
        Exit Function
    End If

    QR_DetermineReturnMetrics = QR_ShouldUseReturnMetrics(targetHeaders, targetCols, srcMap)
End Function

Public Function QR_GetPlanRowIndexes(ByVal loSource As ListObject, ByVal planId As String, Optional ByRef matchCount As Long = 0) As Variant
    Dim filterCol As Long
    filterCol = QR_FindCol(loSource, Array("PlanID", "Plan Id", "Plan"))
    If filterCol = 0 Then
        Err.Raise vbObjectError + 917, , "PlanID column not found in '" & loSource.Name & "'."
    End If

    Dim data As Variant
    data = loSource.DataBodyRange.Value2

    Dim r As Long
    matchCount = 0
    For r = 1 To UBound(data, 1)
        If StrComp(Trim$(CStr(data(r, filterCol))), planId, vbTextCompare) = 0 Then
            matchCount = matchCount + 1
        End If
    Next r

    If matchCount = 0 Then
        Dim emptyResult(1 To 1) As Long
        emptyResult(1) = 0
        QR_GetPlanRowIndexes = emptyResult
        Exit Function
    End If

    Dim indexes() As Long
    ReDim indexes(1 To matchCount)
    Dim idx As Long
    idx = 0
    For r = 1 To UBound(data, 1)
        If StrComp(Trim$(CStr(data(r, filterCol))), planId, vbTextCompare) = 0 Then
            idx = idx + 1
            indexes(idx) = r
        End If
    Next r

    QR_GetPlanRowIndexes = indexes
End Function

Private Function GetPlanRowIndexes(ByVal loSource As ListObject, ByVal planId As String, Optional ByRef matchCount As Long = 0) As Variant
    GetPlanRowIndexes = QR_GetPlanRowIndexes(loSource, planId, matchCount)
End Function

'---------------------------------------------------------
' PDF export
'---------------------------------------------------------
Private Sub QR_ExportPlanPackage(ByVal outFolder As String, ByVal planId As String, ByVal planName As String, ByVal asOfValue As Variant, ByVal wsCover As Worksheet, ByVal wsPeer As Worksheet, ByVal wsPerf As Worksheet, ByVal wsLast As Worksheet)
    If wsCover Is Nothing Or wsPeer Is Nothing Or wsPerf Is Nothing Or wsLast Is Nothing Then
        Err.Raise vbObjectError + 915, , "Missing one or more output sheets for PDF export."
    End If

    Dim pdfPath As String
    Dim fileName As String
    Dim safePlanName As String
    safePlanName = QR_SafeFileName(planName)
    If Len(safePlanName) = 0 Then
        safePlanName = "Plan_" & planId
    End If

    Dim asOfText As String
    asOfText = QR_AsOfText(asOfValue)

    fileName = safePlanName & " " & asOfText & ".pdf"
    pdfPath = outFolder & "\" & fileName

    Dim tempBook As Workbook
    gQR_LastStep = "Copy temp workbook"
    ThisWorkbook.Worksheets(Array(wsCover.Name, wsPeer.Name, wsPerf.Name, wsLast.Name)).Copy
    Set tempBook = ActiveWorkbook

    Dim wsCoverTemp As Worksheet
    Dim wsPeerTemp As Worksheet
    Dim wsPerfTemp As Worksheet
    Dim wsLastTemp As Worksheet
    Set wsCoverTemp = tempBook.Worksheets(wsCover.Name)
    Set wsPeerTemp = tempBook.Worksheets(wsPeer.Name)
    Set wsPerfTemp = tempBook.Worksheets(wsPerf.Name)
    Set wsLastTemp = tempBook.Worksheets(wsLast.Name)

    gQR_LastStep = "Apply export layout"
    QR_ApplyUnifiedExportLayout wsCoverTemp, wsPeerTemp, wsPerfTemp, wsLastTemp
    QR_PrepareCoverForExport wsCoverTemp
    On Error GoTo ExportFallback
    gQR_LastStep = "Set print areas"
    QR_SetTempPrintAreas tempBook
    gQR_LastStep = "Apply page breaks"
    On Error Resume Next
    QR_KeepBlocksTogether wsPerfTemp, 3, 8, 3, True
    QR_KeepBlocksTogether wsPeerTemp, 3, 9, 2, False
    On Error GoTo ExportFallback
    gQR_LastStep = "Normalize peer column I"
    QR_NormalizePeerColumnI wsPeerTemp
    gQR_LastStep = "Export PDF"
    tempBook.ExportAsFixedFormat Type:=xlTypePDF, fileName:=pdfPath, Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, IgnorePrintAreas:=False, OpenAfterPublish:=False
    GoTo ExportDone

ExportFallback:
    Dim exportErr As String
    exportErr = Err.Source & " - " & Err.Description
    Err.Clear
    On Error Resume Next
    tempBook.ExportAsFixedFormat Type:=xlTypePDF, fileName:=pdfPath, Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, IgnorePrintAreas:=True, OpenAfterPublish:=False
    If Err.Number <> 0 Then
        MsgBox "Export failed: " & exportErr & vbCrLf & Err.Source & " - " & Err.Description, vbCritical
        Err.Clear
    End If

ExportDone:
    Application.CutCopyMode = False
    tempBook.Close SaveChanges:=False
    On Error GoTo 0
End Sub

'---------------------------------------------------------
' Utilities
'---------------------------------------------------------
Private Function QR_FindYChartsTable(ByVal requiredHeaders As Variant) As ListObject
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        Dim lo As ListObject
        For Each lo In ws.ListObjects
            If QR_TableHasHeaders(lo, requiredHeaders) Then
                Set QR_FindYChartsTable = lo
                Exit Function
            End If
        Next lo
    Next ws
End Function

Private Function QR_TableHasHeaders(ByVal lo As ListObject, ByVal requiredHeaders As Variant) As Boolean
    Dim i As Long
    For i = LBound(requiredHeaders) To UBound(requiredHeaders)
        If QR_FindCol(lo, Array(requiredHeaders(i))) = 0 Then
            QR_TableHasHeaders = False
            Exit Function
        End If
    Next i
    QR_TableHasHeaders = True
End Function

Private Function QR_GetOutputFolder() As String
    If ThisWorkbook.Path <> "" Then
        If Len(OUTPUT_FOLDER) = 0 Then
            QR_GetOutputFolder = ThisWorkbook.Path
        Else
            QR_GetOutputFolder = ThisWorkbook.Path & "\" & OUTPUT_FOLDER
        End If
        Exit Function
    End If

    QR_GetOutputFolder = QR_PickFolder("Choose folder for PDFs")
End Function

Private Sub QR_ApplyUnifiedExportLayout(ByVal wsCover As Worksheet, ByVal wsPeer As Worksheet, ByVal wsPerf As Worksheet, ByVal wsLast As Worksheet)
    Dim refSheet As Worksheet
    If Not wsPeer Is Nothing Then
        Set refSheet = wsPeer
    ElseIf Not wsPerf Is Nothing Then
        Set refSheet = wsPerf
    Else
        Set refSheet = wsCover
    End If

    Dim refSetup As PageSetup
    If Not refSheet Is Nothing Then
        Set refSetup = refSheet.PageSetup
    End If

    Dim sheets As Variant
    sheets = Array(wsCover, wsPeer, wsPerf, wsLast)

    Dim i As Long
    For i = LBound(sheets) To UBound(sheets)
        Dim ws As Worksheet
        Set ws = sheets(i)
        If Not ws Is Nothing Then
            With ws.PageSetup
                .DifferentFirstPageHeaderFooter = False
                .OddAndEvenPagesHeaderFooter = False
                .LeftFooter = "Source: Ycharts"
                .CenterFooter = "&P of &N"
                .RightFooter = "Advisory Services offered through First Pacific Financial, Inc."
                .Orientation = xlLandscape
                .Zoom = False
                .FitToPagesWide = 1
                .FitToPagesTall = False
                If Not refSheet Is Nothing Then
                    .LeftMargin = refSetup.LeftMargin
                    .RightMargin = refSetup.RightMargin
                    .TopMargin = refSetup.TopMargin
                    .BottomMargin = refSetup.BottomMargin
                    .HeaderMargin = refSetup.HeaderMargin
                    .FooterMargin = refSetup.FooterMargin
                    .CenterHorizontally = refSetup.CenterHorizontally
                    .CenterVertically = refSetup.CenterVertically
                End If
                If LCase$(ws.Name) = LCase$(SH_COVER) Then
                    .LeftHeader = ""
                    .CenterHeader = ""
                    .RightHeader = ""
                End If
            End With
        End If
    Next i
End Sub

Private Sub QR_PrepareCoverForExport(ByVal wsCover As Worksheet)
    If wsCover Is Nothing Then
        Exit Sub
    End If

    wsCover.ResetAllPageBreaks

    With wsCover.Range("A16:M16")
        .HorizontalAlignment = xlCenterAcrossSelection
        .VerticalAlignment = xlCenter
        .ShrinkToFit = True
        .WrapText = False
    End With

    With wsCover.Range("A22:M22")
        .HorizontalAlignment = xlCenterAcrossSelection
        .VerticalAlignment = xlCenter
        .ShrinkToFit = True
        .WrapText = False
    End With

    wsCover.Range("A31:M500").Clear
End Sub

Private Sub QR_SetTempPrintAreas(ByVal wb As Workbook)
    Dim wsCover As Worksheet
    Dim wsPeer As Worksheet
    Dim wsPerf As Worksheet
    Dim wsLast As Worksheet

    Set wsCover = wb.Worksheets(SH_COVER)
    Set wsPeer = wb.Worksheets(SH_PEER)
    Set wsPerf = wb.Worksheets(SH_PERF)
    Set wsLast = wb.Worksheets(SH_LAST)

    Dim endRowCover As Long
    endRowCover = wsCover.Cells(wsCover.Rows.Count, "A").End(xlUp).Row
    If endRowCover < 25 Then
        endRowCover = 25
    End If
    wsCover.PageSetup.PrintArea = "$A$1:$M$25"

    Dim endRowPeer As Long
    endRowPeer = wsPeer.Cells(wsPeer.Rows.Count, "A").End(xlUp).Row
    If endRowPeer < 5 Then
        endRowPeer = 5
    End If
    wsPeer.PageSetup.PrintTitleRows = "$1:$4"
    wsPeer.PageSetup.PrintArea = "$A$1:$I$" & endRowPeer

    Dim endRowPerf As Long
    endRowPerf = wsPerf.Cells(wsPerf.Rows.Count, "A").End(xlUp).Row
    If endRowPerf < 5 Then
        endRowPerf = 5
    End If
    wsPerf.PageSetup.PrintTitleRows = "$1:$4"
    wsPerf.PageSetup.PrintArea = "$A$1:$H$" & endRowPerf

    wsLast.PageSetup.PrintArea = "$A$1:$M$29"
End Sub

Private Sub QR_SetNamedText(ByVal ws As Worksheet, ByVal nameText As String, ByVal newValue As Variant)
    On Error Resume Next
    ws.Parent.Names(nameText).RefersToRange.Value = newValue
    If Err.Number <> 0 Then
        Err.Clear
        ws.Names(nameText).RefersToRange.Value = newValue
    End If
    On Error GoTo 0
End Sub

Private Sub QR_DefineName(ByVal wb As Workbook, ByVal nameText As String, ByVal targetRange As Range)
    On Error Resume Next
    wb.Names(nameText).Delete
    On Error GoTo 0
    wb.Names.Add Name:=nameText, RefersTo:=targetRange
End Sub

Private Sub QR_EnsureName(ByVal wb As Workbook, ByVal nameText As String, ByVal targetRange As Range)
    If wb Is Nothing Then
        Exit Sub
    End If
    If targetRange Is Nothing Then
        Exit Sub
    End If

    Dim nm As Name
    Dim refers As String
    refers = "=" & targetRange.Address(External:=True)

    On Error Resume Next
    Set nm = wb.Names(nameText)
    On Error GoTo 0

    If nm Is Nothing Then
        wb.Names.Add Name:=nameText, RefersTo:=refers
    Else
        nm.RefersTo = refers
    End If
End Sub

Private Function QR_GetTemplateSheet(ByVal targetName As String, ByVal sampleName As String) As Worksheet
    Dim wsTarget As Worksheet
    Dim wsSample As Worksheet

    Set wsTarget = QR_GetOrCreateSheet(targetName)
    Set wsSample = QR_GetSheet(sampleName, False)

    If Not wsSample Is Nothing Then
        QR_CopyTemplateFormatting wsTarget, wsSample
    End If

    Set QR_GetTemplateSheet = wsTarget
End Function

Private Sub QR_CopyTemplateFormatting(ByVal wsTarget As Worksheet, ByVal wsSample As Worksheet)
    If wsTarget Is Nothing Then
        Exit Sub
    End If
    If wsSample Is Nothing Then
        Exit Sub
    End If

    Dim lastCol As Long
    lastCol = wsSample.Cells(1, wsSample.Columns.Count).End(xlToLeft).Column
    If lastCol < 1 Then
        lastCol = 1
    End If

    Dim lastRow As Long
    lastRow = wsSample.Cells(wsSample.Rows.Count, 1).End(xlUp).Row
    If lastRow < 1 Then
        lastRow = 1
    End If

    wsSample.Range(wsSample.Cells(1, 1), wsSample.Cells(lastRow, lastCol)).Copy
    wsTarget.Range("A1").PasteSpecial Paste:=xlPasteFormats
    wsTarget.Range("A1").PasteSpecial Paste:=xlPasteColumnWidths
    Application.CutCopyMode = False

    Dim c As Long
    For c = 1 To lastCol
        wsTarget.Columns(c).ColumnWidth = wsSample.Columns(c).ColumnWidth
    Next c

    Dim r As Long
    For r = 1 To lastRow
        wsTarget.Rows(r).RowHeight = wsSample.Rows(r).RowHeight
    Next r

    With wsTarget.PageSetup
        .Orientation = wsSample.PageSetup.Orientation
        .Zoom = wsSample.PageSetup.Zoom
        .FitToPagesWide = wsSample.PageSetup.FitToPagesWide
        .FitToPagesTall = wsSample.PageSetup.FitToPagesTall
        .LeftMargin = wsSample.PageSetup.LeftMargin
        .RightMargin = wsSample.PageSetup.RightMargin
        .TopMargin = wsSample.PageSetup.TopMargin
        .BottomMargin = wsSample.PageSetup.BottomMargin
        .HeaderMargin = wsSample.PageSetup.HeaderMargin
        .FooterMargin = wsSample.PageSetup.FooterMargin
        .CenterHorizontally = wsSample.PageSetup.CenterHorizontally
        .CenterVertically = wsSample.PageSetup.CenterVertically
    End With
End Sub

Private Sub QR_PositionSheetBetween(ByVal wsTarget As Worksheet, ByVal wsAfter As Worksheet, ByVal wsBefore As Worksheet)
    If wsTarget Is Nothing Then
        Exit Sub
    End If

    On Error Resume Next
    If Not wsBefore Is Nothing Then
        If wsTarget.Index <> wsBefore.Index - 1 Then
            wsTarget.Move Before:=wsBefore
        End If
    ElseIf Not wsAfter Is Nothing Then
        If wsTarget.Index <> wsAfter.Index + 1 Then
            wsTarget.Move After:=wsAfter
        End If
    End If
    On Error GoTo 0
End Sub

Private Sub QR_EnsureSheetOrder(ByVal wsCover As Worksheet, ByVal wsPeer As Worksheet, ByVal wsPerf As Worksheet, ByVal wsLast As Worksheet)
    On Error Resume Next
    If Not wsCover Is Nothing Then
        wsCover.Move Before:=ThisWorkbook.Worksheets(1)
    End If
    If Not wsPeer Is Nothing Then
        wsPeer.Move After:=wsCover
    End If
    If Not wsPerf Is Nothing Then
        wsPerf.Move After:=wsPeer
    End If
    If Not wsLast Is Nothing Then
        wsLast.Move After:=wsPerf
    End If
    On Error GoTo 0
End Sub

Private Sub QR_RecreateButtonsOnSheet(ByVal ws As Worksheet)
    If ws Is Nothing Then
        Exit Sub
    End If

    Dim shp As Shape
    For Each shp In ws.Shapes
        If shp.Name = BTN_PRINT_ONE Or shp.Name = BTN_PRINT_ALL Then
            shp.Delete
        End If
    Next shp

    Dim topLeft As Range
    Dim btnAll As Button
    Dim btnOne As Button

    Set topLeft = ws.Range("A2")
    Set btnAll = ws.Buttons.Add(topLeft.Left, topLeft.Top, 170, 28)
    btnAll.Name = BTN_PRINT_ALL
    btnAll.OnAction = ThisWorkbook.Name & "!QM_PrintPlanSequence_Main"
    btnAll.Characters.Text = "Print All Plans"

    Set topLeft = ws.Range("A3")
    Set btnOne = ws.Buttons.Add(topLeft.Left, topLeft.Top, 170, 28)
    btnOne.Name = BTN_PRINT_ONE
    btnOne.OnAction = ThisWorkbook.Name & "!QM_PrintPlanSequence_SinglePlan"
    btnOne.Characters.Text = "Print One Plan"
End Sub

Private Sub QR_GetPlanList(ByRef wsPlans As Worksheet, ByRef loPlans As ListObject)
    QR_ResolvePlansTable wsPlans, loPlans
End Sub

Private Sub QR_ResolvePlansTable(ByRef wsPlans As Worksheet, ByRef loPlans As ListObject)
    On Error GoTo Fail
    Set wsPlans = ThisWorkbook.Worksheets(SH_PLANS)
    Set loPlans = wsPlans.ListObjects(TBL_PLANS)
    Exit Sub
Fail:
    Err.Raise vbObjectError + 930, , "Required sheet '" & SH_PLANS & "' or table '" & TBL_PLANS & "' not found."
End Sub

Private Sub QR_SortPlansTable(ByVal loPlans As ListObject)
    Dim sortFields As Sort
    Set sortFields = loPlans.Sort

    sortFields.SortFields.Clear

    Dim colPlanName As Long
    Dim colBroad As Long
    Dim colCategory As Long
    Dim colOrder As Long
    Dim colFund As Long

    colPlanName = QR_FindCol(loPlans, Array("Official Plan Name", "OfficialPlanName", "PlanName", "OfficialName", "Name"))
    colBroad = QR_FindCol(loPlans, Array("BroadCategory", "Broad Category", "Broad Asset Class", "BroadAssetClass"))
    colCategory = QR_FindCol(loPlans, Array("Category"))
    colOrder = QR_FindCol(loPlans, Array("Order"))
    colFund = QR_FindCol(loPlans, Array("FundName_Display", "Fund Name", "FundName"))

    If colPlanName > 0 Then
        sortFields.SortFields.Add Key:=loPlans.ListColumns(colPlanName).Range, SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
    End If

    If colBroad > 0 Then
        sortFields.SortFields.Add Key:=loPlans.ListColumns(colBroad).Range, SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
    End If

    If colCategory > 0 Then
        sortFields.SortFields.Add Key:=loPlans.ListColumns(colCategory).Range, SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
    End If

    If colOrder > 0 Then
        sortFields.SortFields.Add Key:=loPlans.ListColumns(colOrder).Range, SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
    End If

    If colFund > 0 Then
        sortFields.SortFields.Add Key:=loPlans.ListColumns(colFund).Range, SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
    End If

    If sortFields.SortFields.Count = 0 Then
        MsgBox "No sortable columns found on '" & TBL_PLANS & "'.", vbExclamation
        Exit Sub
    End If

    With sortFields
        .SetRange loPlans.Range
        .Header = xlYes
        .MatchCase = False
        .Orientation = xlTopToBottom
        .Apply
    End With
End Sub

Private Function QR_GetSheet(ByVal shName As String, ByVal required As Boolean) As Worksheet
    On Error Resume Next
    Set QR_GetSheet = ThisWorkbook.Worksheets(shName)
    On Error GoTo 0

    If QR_GetSheet Is Nothing And required Then
        Err.Raise vbObjectError + 910, , "Missing sheet: " & shName
    End If
End Function

Private Function QR_GetOrCreateSheet(ByVal shName As String) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(shName)
    On Error GoTo 0

    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = shName
    End If

    Set QR_GetOrCreateSheet = ws
End Function

Private Function QR_GetListObject(ByVal ws As Worksheet, ByVal tableName As String) As ListObject
    Dim lo As ListObject

    On Error Resume Next
    Set lo = ws.ListObjects(tableName)
    On Error GoTo 0

    If lo Is Nothing Then
        If ws.ListObjects.Count > 0 Then
            Set lo = ws.ListObjects(1)
        End If
    End If

    Set QR_GetListObject = lo
End Function

Private Function QR_FindCol(ByVal lo As ListObject, ByVal headerCandidates As Variant) As Long
    Dim c As Long
    For c = 1 To lo.ListColumns.Count
        Dim h As String
        h = QR_Norm(lo.HeaderRowRange.Cells(1, c).Value)

        Dim i As Long
        For i = LBound(headerCandidates) To UBound(headerCandidates)
            If h = QR_Norm(CStr(headerCandidates(i))) Then
                QR_FindCol = c
                Exit Function
            End If
        Next i
    Next c

    QR_FindCol = 0
End Function

Private Function QR_Norm(ByVal s As Variant) As String
    Dim t As String
    t = LCase$(Trim$(CStr(s)))
    t = Replace(t, "_", "")
    t = Replace(t, "-", "")
    t = Replace(t, " ", "")
    QR_Norm = t
End Function

Private Function QR_IsSheetBlank(ByVal ws As Worksheet) As Boolean
    QR_IsSheetBlank = (ws.UsedRange.Count = 1 And Len(Trim$(CStr(ws.Range("A1").Value))) = 0)
End Function

Private Function QR_FindHeaderRow(ByVal ws As Worksheet, ByVal headerCandidates As Variant) As Long
    Dim r As Long
    Dim c As Long
    Dim maxCol As Long
    maxCol = 50
    For r = 1 To 30
        For c = 1 To maxCol
            Dim cellValue As String
            cellValue = QR_Norm(ws.Cells(r, c).Value)
            Dim i As Long
            For i = LBound(headerCandidates) To UBound(headerCandidates)
                If cellValue = QR_Norm(CStr(headerCandidates(i))) Then
                    QR_FindHeaderRow = r
                    Exit Function
                End If
            Next i
        Next c
    Next r
End Function

Private Function QR_FindHeaderIndex(ByVal headers As Variant, ByVal headerName As String) As Long
    Dim col As Long
    For col = 1 To UBound(headers, 2)
        If QR_Norm(headers(1, col)) = QR_Norm(headerName) Then
            QR_FindHeaderIndex = col
            Exit Function
        End If
    Next col
    QR_FindHeaderIndex = 0
End Function

Private Function QR_ShouldUseReturnMetrics(ByVal targetHeaders As Variant, ByVal targetCols As Long, ByVal srcMap As Object) As Boolean
    If Not srcMap.Exists(QR_Norm("Return_1Yr")) Then
        Exit Function
    End If

    Dim c As Long
    For c = 1 To targetCols
        Dim headerName As String
        headerName = LCase$(Trim$(CStr(targetHeaders(1, c))))
        If InStr(headerName, "std") > 0 Or InStr(headerName, "return") > 0 Or InStr(headerName, "yr") > 0 Then
            QR_ShouldUseReturnMetrics = True
            Exit Function
        End If
    Next c
End Function

Private Function QR_MapHeaderToSourceKey(ByVal headerName As String, ByVal useReturnMetrics As Boolean) As String
    Dim normalized As String
    normalized = QR_Norm(headerName)

    If Len(normalized) = 0 Then
        QR_MapHeaderToSourceKey = "FundName_Display"
        Exit Function
    End If

    Select Case normalized
        Case "fundname", "fundnamedisplay", "fundname_display", "fund"
            QR_MapHeaderToSourceKey = "FundName_Display"
        Case "ticker"
            QR_MapHeaderToSourceKey = "Ticker"
        Case "category"
            QR_MapHeaderToSourceKey = "Category"
        Case "planassets", "assets", "marketvalue", "assetsinplan"
            QR_MapHeaderToSourceKey = "MarketValue"
        Case "%oftotalassets", "percentoftotalassets", "%assetsinplan", "%assets", "inplan", "%inplan", "percentinplan"
            QR_MapHeaderToSourceKey = "% OF TOTAL ASSETS"
        Case "1yr", "1year"
            If useReturnMetrics Then
                QR_MapHeaderToSourceKey = "Return_1Yr"
            Else
                QR_MapHeaderToSourceKey = "Rank_1Yr"
            End If
        Case "3yrs", "3yr", "3years"
            If useReturnMetrics Then
                QR_MapHeaderToSourceKey = "Return_3Yr"
            Else
                QR_MapHeaderToSourceKey = "Rank_3Yr"
            End If
        Case "5yrs", "5yr", "5years"
            If useReturnMetrics Then
                QR_MapHeaderToSourceKey = "Return_5Yr"
            Else
                QR_MapHeaderToSourceKey = "Rank_5Yr"
            End If
        Case "10yrs", "10yr", "10years"
            If useReturnMetrics Then
                QR_MapHeaderToSourceKey = "Return_10Yr"
            Else
                QR_MapHeaderToSourceKey = "Rank_10Yr"
            End If
        Case "expenseratio", "expense", "ratio"
            QR_MapHeaderToSourceKey = "ExpenseRatio"
        Case "stddev", "stddev5yr", "stddev5years", "stddev5yrs", "5years"
            QR_MapHeaderToSourceKey = "StdDev_5Yr"
        Case "index1yr", "index1year", "benchmark1yr", "benchmark1year"
            QR_MapHeaderToSourceKey = "IndexReturn_1Yr"
        Case "index3yr", "index3yrs", "index3year", "benchmark3yr", "benchmark3yrs"
            QR_MapHeaderToSourceKey = "IndexReturn_3Yr"
        Case "index5yr", "index5yrs", "index5year", "benchmark5yr", "benchmark5yrs"
            QR_MapHeaderToSourceKey = "IndexReturn_5Yr"
        Case "index10yr", "index10yrs", "index10year", "benchmark10yr", "benchmark10yrs"
            QR_MapHeaderToSourceKey = "IndexReturn_10Yr"
        Case "average1yr", "avg1yr", "categoryaverage1yr"
            QR_MapHeaderToSourceKey = "CategoryAverage_Return_1Yr"
        Case "average3yr", "avg3yr", "categoryaverage3yr"
            QR_MapHeaderToSourceKey = "CategoryAverage_Return_3Yr"
        Case "average5yr", "avg5yr", "categoryaverage5yr"
            QR_MapHeaderToSourceKey = "CategoryAverage_Return_5Yr"
        Case "average10yr", "avg10yr", "categoryaverage10yr"
            QR_MapHeaderToSourceKey = "CategoryAverage_Return_10Yr"
        Case Else
            QR_MapHeaderToSourceKey = headerName
    End Select
End Function

Private Sub QR_RebuildRowsWithCategories(ByVal ws As Worksheet, ByVal dataStartRow As Long, ByVal targetCols As Long, ByVal targetHeaders As Variant, ByVal sourceData As Variant, ByVal srcMap As Object, ByVal useReturnMetrics As Boolean, ByVal rowIndexes As Variant, ByRef outputFundCount As Long, ByVal outputTickers As Object)
    Dim r As Long
    Dim c As Long
    Dim outRows As Collection
    Set outRows = New Collection
    outputFundCount = 0

    If useReturnMetrics Then
        QR_AddBlankRow outRows, targetCols
    End If

    Dim broadCol As Long
    Dim assetClassCol As Long
    Dim categoryCol As Long
    Dim orderCol As Long
    Dim marketValueCol As Long

    broadCol = QR_FindSourceIndex(srcMap, "BroadCategory")
    assetClassCol = QR_FindSourceIndex(srcMap, "BroadAssetClass")
    categoryCol = QR_FindSourceIndex(srcMap, "Category")
    orderCol = QR_FindSourceIndex(srcMap, "Order")
    marketValueCol = QR_FindSourceIndex(srcMap, "MarketValue")

    Dim targetMarketCol As Long
    targetMarketCol = QR_FindTargetColumn(targetHeaders, targetCols, "MarketValue", useReturnMetrics)

    Dim fundNameCol As Long
    fundNameCol = QR_FindSourceIndex(srcMap, "FundName_Display")

    Dim lastBroad As String
    Dim lastCategory As String
    Dim totalAssets As Double

    Dim indexLabelCol As Long
    Dim avgReturnCols(1 To 4) As Long
    Dim indexReturnCols(1 To 4) As Long

    If useReturnMetrics Then
        indexLabelCol = QR_FindSourceIndex(srcMap, "IndexBenchmark")
        If indexLabelCol = 0 Then
            indexLabelCol = QR_FindSourceIndex(srcMap, "IndexSymbol")
        End If

        indexReturnCols(1) = QR_FindSourceIndex(srcMap, "IndexReturn_1Yr")
        indexReturnCols(2) = QR_FindSourceIndex(srcMap, "IndexReturn_3Yr")
        indexReturnCols(3) = QR_FindSourceIndex(srcMap, "IndexReturn_5Yr")
        indexReturnCols(4) = QR_FindSourceIndex(srcMap, "IndexReturn_10Yr")

        avgReturnCols(1) = QR_FindSourceIndex(srcMap, "CategoryAverage_Return_1Yr")
        avgReturnCols(2) = QR_FindSourceIndex(srcMap, "CategoryAverage_Return_3Yr")
        avgReturnCols(3) = QR_FindSourceIndex(srcMap, "CategoryAverage_Return_5Yr")
        avgReturnCols(4) = QR_FindSourceIndex(srcMap, "CategoryAverage_Return_10Yr")
    End If

    Dim lastIndexLabel As String
    Dim lastIndexValues(1 To 4) As Variant
    Dim lastAvgValues(1 To 4) As Variant
    Dim haveFundSinceCategory As Boolean

    If marketValueCol > 0 Then
        totalAssets = 0
    End If

    Dim idx As Long
    For idx = LBound(rowIndexes) To UBound(rowIndexes)
        r = rowIndexes(idx)
        If r = 0 Then
            GoTo NextSourceRow
        End If

        Dim broadLabel As String
        Dim categoryLabel As String

        broadLabel = ""
        categoryLabel = ""

        If broadCol > 0 Then
            broadLabel = Trim$(CStr(sourceData(r, broadCol)))
        End If
        If Len(broadLabel) = 0 And assetClassCol > 0 Then
            broadLabel = Trim$(CStr(sourceData(r, assetClassCol)))
        End If

        broadLabel = QR_NormalizeCategoryLabel(broadLabel)

        If categoryCol > 0 Then
            categoryLabel = QR_NormalizeCategoryLabel(Trim$(CStr(sourceData(r, categoryCol))))
            Dim normalizedCategory As String
            normalizedCategory = QR_Norm(categoryLabel)
            If normalizedCategory = "targetdatefund" Or normalizedCategory = "targetdatefunds" Then
                categoryLabel = vbNullString
            End If
        End If

        If Len(broadLabel) > 0 And StrComp(broadLabel, lastBroad, vbTextCompare) <> 0 Then
            If useReturnMetrics And Len(lastCategory) > 0 And haveFundSinceCategory Then
                QR_AddIndexAndAverageRows outRows, targetCols, targetHeaders, useReturnMetrics, lastCategory, lastIndexLabel, lastIndexValues, lastAvgValues
            End If
            QR_AddLabelRow outRows, targetCols, broadLabel
            lastBroad = broadLabel
            lastCategory = vbNullString
            haveFundSinceCategory = False
        End If

        If Len(categoryLabel) > 0 And StrComp(categoryLabel, lastCategory, vbTextCompare) <> 0 And StrComp(categoryLabel, broadLabel, vbTextCompare) <> 0 Then
            If useReturnMetrics And Len(lastCategory) > 0 And haveFundSinceCategory Then
                QR_AddIndexAndAverageRows outRows, targetCols, targetHeaders, useReturnMetrics, lastCategory, lastIndexLabel, lastIndexValues, lastAvgValues
            End If
            QR_AddLabelRow outRows, targetCols, categoryLabel
            lastCategory = categoryLabel
            haveFundSinceCategory = False
        End If

        Dim rowData() As Variant
        ReDim rowData(1 To targetCols)
        For c = 1 To targetCols
            Dim key As String
            key = QR_MapHeaderToSourceKey(CStr(targetHeaders(1, c)), useReturnMetrics)
            If Len(key) > 0 And srcMap.Exists(QR_Norm(key)) Then
                rowData(c) = QR_CleanZeroValue(key, sourceData(r, srcMap(QR_Norm(key))))
            Else
                rowData(c) = vbNullString
            End If
        Next c
        outRows.Add rowData
        outputFundCount = outputFundCount + 1
        haveFundSinceCategory = True
        QR_RecordOutputTicker outputTickers, sourceData, r, srcMap

        If marketValueCol > 0 Then
            If IsNumeric(sourceData(r, marketValueCol)) Then
                totalAssets = totalAssets + CDbl(sourceData(r, marketValueCol))
            End If
        End If

        If useReturnMetrics Then
            lastIndexLabel = ""
            If indexLabelCol > 0 Then
                lastIndexLabel = Trim$(CStr(sourceData(r, indexLabelCol)))
            End If
            lastIndexValues(1) = QR_GetSourceValue(sourceData, r, indexReturnCols(1))
            lastIndexValues(2) = QR_GetSourceValue(sourceData, r, indexReturnCols(2))
            lastIndexValues(3) = QR_GetSourceValue(sourceData, r, indexReturnCols(3))
            lastIndexValues(4) = QR_GetSourceValue(sourceData, r, indexReturnCols(4))

            lastAvgValues(1) = QR_GetSourceValue(sourceData, r, avgReturnCols(1))
            lastAvgValues(2) = QR_GetSourceValue(sourceData, r, avgReturnCols(2))
            lastAvgValues(3) = QR_GetSourceValue(sourceData, r, avgReturnCols(3))
            lastAvgValues(4) = QR_GetSourceValue(sourceData, r, avgReturnCols(4))
        End If

NextSourceRow:
    Next idx

    If useReturnMetrics And Len(lastCategory) > 0 And haveFundSinceCategory Then
        QR_AddIndexAndAverageRows outRows, targetCols, targetHeaders, useReturnMetrics, lastCategory, lastIndexLabel, lastIndexValues, lastAvgValues
    End If

    If Not useReturnMetrics And totalAssets > 0 And targetMarketCol > 0 Then
        QR_AddBlankRow outRows, targetCols
        QR_AddTotalAssetsRow outRows, targetCols, targetMarketCol, totalAssets
    End If

    Dim outCount As Long
    outCount = outRows.Count

    QR_ClearRangeData ws, dataStartRow, targetCols
    If outCount = 0 Then
        Exit Sub
    End If

    Dim outputArr() As Variant
    ReDim outputArr(1 To outCount, 1 To targetCols)

    Dim i As Long
    For i = 1 To outCount
        Dim rowArr As Variant
        rowArr = outRows(i)
        For c = 1 To targetCols
            outputArr(i, c) = rowArr(c)
        Next c
    Next i

    ws.Cells(dataStartRow, 1).Resize(outCount, targetCols).Value = outputArr
    QR_FormatOutputRange ws, dataStartRow, outCount, targetCols, targetHeaders, useReturnMetrics
    If useReturnMetrics Then
        QR_DebugValidatePerfAverages ws, dataStartRow, outCount, targetCols, targetHeaders
        QR_KeepPerfBlocksTogether ws, dataStartRow, targetCols
    End If
End Sub

Private Function QR_FindSourceIndex(ByVal srcMap As Object, ByVal headerName As String) As Long
    If srcMap.Exists(QR_Norm(headerName)) Then
        QR_FindSourceIndex = srcMap(QR_Norm(headerName))
    Else
        QR_FindSourceIndex = 0
    End If
End Function

Private Sub QR_AddLabelRow(ByVal rows As Collection, ByVal targetCols As Long, ByVal labelText As String)
    Dim rowData() As Variant
    ReDim rowData(1 To targetCols)
    rowData(1) = labelText
    rows.Add rowData
End Sub

Private Sub QR_AddTotalAssetsRow(ByVal rows As Collection, ByVal targetCols As Long, ByVal targetValueCol As Long, ByVal totalAssets As Double)
    Dim rowData() As Variant
    ReDim rowData(1 To targetCols)
    rowData(1) = "Total Assets"
    rowData(targetValueCol) = totalAssets
    rows.Add rowData
End Sub

Private Sub QR_AddBlankRow(ByVal rows As Collection, ByVal targetCols As Long)
    Dim rowData() As Variant
    ReDim rowData(1 To targetCols)
    rows.Add rowData
End Sub

Private Sub QR_AddIndexAndAverageRows(ByVal rows As Collection, ByVal targetCols As Long, ByVal targetHeaders As Variant, ByVal useReturnMetrics As Boolean, ByVal categoryLabel As String, ByVal indexLabel As String, ByVal indexValues As Variant, ByVal avgValues As Variant)
    Dim returnCols As Variant
    returnCols = QR_GetReturnColumns(targetHeaders, targetCols)

    Dim effectiveIndexLabel As String
    effectiveIndexLabel = indexLabel
    If Len(Trim$(effectiveIndexLabel)) = 0 And QR_IndexValuesPresent(indexValues) Then
        effectiveIndexLabel = "Benchmark"
    End If

    If QR_ShouldIncludeIndexRow(categoryLabel, effectiveIndexLabel, indexValues) Then
        Dim indexRow() As Variant
        ReDim indexRow(1 To targetCols)
        indexRow(1) = QR_FormatIndexLabel(categoryLabel, effectiveIndexLabel)
        QR_AssignReturnValues indexRow, returnCols, indexValues
        rows.Add indexRow
    End If

    Dim avgRow() As Variant
    ReDim avgRow(1 To targetCols)
    avgRow(1) = "Average"
    QR_AssignReturnValues avgRow, returnCols, avgValues
    rows.Add avgRow
End Sub

Private Sub QR_RecordOutputTicker(ByVal outputTickers As Object, ByVal sourceData As Variant, ByVal rowIndex As Long, ByVal srcMap As Object)
    If outputTickers Is Nothing Then
        Exit Sub
    End If

    Dim tickerCol As Long
    tickerCol = QR_FindSourceIndex(srcMap, "Ticker")
    If tickerCol = 0 Then
        Exit Sub
    End If

    Dim tickerValue As String
    tickerValue = Trim$(CStr(sourceData(rowIndex, tickerCol)))
    If Len(tickerValue) = 0 Then
        Exit Sub
    End If

    If Not outputTickers.Exists(tickerValue) Then
        outputTickers.Add tickerValue, True
    End If
End Sub

Private Sub QR_EnsureOutputCount(ByVal planId As String, ByVal sourceData As Variant, ByVal filterCol As Long, ByVal expectedCount As Long, ByVal srcMap As Object, ByVal outputTickers As Object, ByVal outputCount As Long)
    If expectedCount = outputCount Then
        Exit Sub
    End If

    QR_LogMissingFunds planId, sourceData, filterCol, srcMap, outputTickers
    Err.Raise vbObjectError + 918, , "Fund count mismatch for PlanID " & planId & ". Source rows: " & expectedCount & " Output fund rows: " & outputCount
End Sub

Private Sub QR_LogMissingFunds(ByVal planId As String, ByVal sourceData As Variant, ByVal filterCol As Long, ByVal srcMap As Object, ByVal outputTickers As Object)
    Dim wsLog As Worksheet
    Set wsLog = QR_GetOrCreateSheet("99_Log_MissingFunds")

    Dim nextRow As Long
    nextRow = wsLog.Cells(wsLog.Rows.Count, 1).End(xlUp).Row
    If nextRow < 1 Then
        nextRow = 1
    End If

    If nextRow = 1 And Len(Trim$(CStr(wsLog.Cells(1, 1).Value))) = 0 Then
        wsLog.Cells(1, 1).Value = "PlanID"
        wsLog.Cells(1, 2).Value = "FundName_Display"
        wsLog.Cells(1, 3).Value = "Ticker"
        wsLog.Cells(1, 4).Value = "Category"
        wsLog.Cells(1, 5).Value = "BroadCategory"
        wsLog.Cells(1, 6).Value = "BroadAssetClass"
        wsLog.Cells(1, 7).Value = "MarketValue"
        wsLog.Cells(1, 8).Value = "Order"
        nextRow = 2
    Else
        nextRow = nextRow + 1
    End If

    Dim fundCol As Long
    Dim tickerCol As Long
    Dim categoryCol As Long
    Dim broadCol As Long
    Dim assetClassCol As Long
    Dim marketValueCol As Long
    Dim orderCol As Long

    fundCol = QR_FindSourceIndex(srcMap, "FundName_Display")
    tickerCol = QR_FindSourceIndex(srcMap, "Ticker")
    categoryCol = QR_FindSourceIndex(srcMap, "Category")
    broadCol = QR_FindSourceIndex(srcMap, "BroadCategory")
    assetClassCol = QR_FindSourceIndex(srcMap, "BroadAssetClass")
    marketValueCol = QR_FindSourceIndex(srcMap, "MarketValue")
    orderCol = QR_FindSourceIndex(srcMap, "Order")

    Dim r As Long
    For r = 1 To UBound(sourceData, 1)
        If StrComp(Trim$(CStr(sourceData(r, filterCol))), planId, vbTextCompare) <> 0 Then
            GoTo ContinueRow
        End If

        Dim tickerValue As String
        If tickerCol > 0 Then
            tickerValue = Trim$(CStr(sourceData(r, tickerCol)))
        Else
            tickerValue = vbNullString
        End If

        If Len(tickerValue) = 0 Or (Not outputTickers Is Nothing And outputTickers.Exists(tickerValue)) Then
            GoTo ContinueRow
        End If

        wsLog.Cells(nextRow, 1).Value = planId
        If fundCol > 0 Then wsLog.Cells(nextRow, 2).Value = sourceData(r, fundCol)
        wsLog.Cells(nextRow, 3).Value = tickerValue
        If categoryCol > 0 Then wsLog.Cells(nextRow, 4).Value = sourceData(r, categoryCol)
        If broadCol > 0 Then wsLog.Cells(nextRow, 5).Value = sourceData(r, broadCol)
        If assetClassCol > 0 Then wsLog.Cells(nextRow, 6).Value = sourceData(r, assetClassCol)
        If marketValueCol > 0 Then wsLog.Cells(nextRow, 7).Value = sourceData(r, marketValueCol)
        If orderCol > 0 Then wsLog.Cells(nextRow, 8).Value = sourceData(r, orderCol)
        nextRow = nextRow + 1

ContinueRow:
    Next r
End Sub

Private Function QR_ShouldIncludeIndexRow(ByVal categoryLabel As String, ByVal indexLabel As String, ByVal indexValues As Variant) As Boolean
    Dim normalizedCategory As String
    normalizedCategory = LCase$(Trim$(categoryLabel))
    If InStr(normalizedCategory, "target date") > 0 Or InStr(normalizedCategory, "target-date") > 0 Then
        QR_ShouldIncludeIndexRow = False
        Exit Function
    End If

    If Len(Trim$(indexLabel)) > 0 Then
        QR_ShouldIncludeIndexRow = True
        Exit Function
    End If

    QR_ShouldIncludeIndexRow = QR_IndexValuesPresent(indexValues)
End Function

Private Function QR_IndexValuesPresent(ByVal indexValues As Variant) As Boolean
    Dim i As Long
    For i = LBound(indexValues) To UBound(indexValues)
        If IsNumeric(indexValues(i)) Then
            If Len(Trim$(CStr(indexValues(i)))) > 0 Then
                QR_IndexValuesPresent = True
                Exit Function
            End If
        ElseIf Len(Trim$(CStr(indexValues(i)))) > 0 Then
            QR_IndexValuesPresent = True
            Exit Function
        End If
    Next i
    QR_IndexValuesPresent = False
End Function

Private Function QR_FormatIndexLabel(ByVal categoryLabel As String, ByVal indexLabel As String) As String
    If Len(Trim$(categoryLabel)) = 0 Then
        QR_FormatIndexLabel = indexLabel
        Exit Function
    End If

    QR_FormatIndexLabel = categoryLabel & " - " & indexLabel
End Function

Private Sub QR_DebugValidatePerfAverages(ByVal ws As Worksheet, ByVal startRow As Long, ByVal rowCount As Long, ByVal targetCols As Long, ByVal targetHeaders As Variant)
    Dim endRow As Long
    endRow = startRow + rowCount - 1

    Dim headerRow As Long
    headerRow = QR_FindHeaderRow(ws, Array("Ticker"))
    If headerRow = 0 Then
        Exit Sub
    End If

    Dim tickerCol As Long
    tickerCol = QR_FindHeaderIndex(ws.Range(ws.Cells(headerRow, 1), ws.Cells(headerRow, targetCols)).Value2, "Ticker")
    If tickerCol = 0 Then
        Exit Sub
    End If

    Dim r As Long
    Dim currentCategory As String
    Dim hasAverage As Boolean

    For r = startRow To endRow
        Dim labelText As String
        labelText = Trim$(CStr(ws.Cells(r, 1).Value))
        Dim tickerValue As String
        tickerValue = Trim$(CStr(ws.Cells(r, tickerCol).Value))

        If Len(labelText) > 0 And Len(tickerValue) = 0 Then
            If QR_IsIncludedBroadCategory(labelText) Then
                If Len(currentCategory) > 0 And Not hasAverage Then
                    Debug.Print "Missing Average row for category '" & currentCategory & "' on sheet '" & ws.Name & "'"
                End If
                currentCategory = vbNullString
                hasAverage = False
            ElseIf InStr(1, labelText, "Average", vbTextCompare) > 0 Then
                hasAverage = True
            Else
                If Len(currentCategory) > 0 And Not hasAverage Then
                    Debug.Print "Missing Average row for category '" & currentCategory & "' on sheet '" & ws.Name & "'"
                End If
                currentCategory = labelText
                hasAverage = False
            End If
        End If
    Next r

    If Len(currentCategory) > 0 And Not hasAverage Then
        Debug.Print "Missing Average row for category '" & currentCategory & "' on sheet '" & ws.Name & "'"
    End If
End Sub

Private Sub QR_KeepPerfBlocksTogether(ByVal ws As Worksheet, ByVal startRow As Long, ByVal targetCols As Long)
    If ws Is Nothing Then
        Exit Sub
    End If

    Dim headerRow As Long
    headerRow = QR_FindHeaderRow(ws, Array("Ticker"))
    If headerRow = 0 Then
        Exit Sub
    End If

    Dim tickerCol As Long
    tickerCol = QR_FindHeaderIndex(ws.Range(ws.Cells(headerRow, 1), ws.Cells(headerRow, targetCols)).Value2, "Ticker")
    If tickerCol = 0 Then
        Exit Sub
    End If

    Dim lastCol As Long
    lastCol = ws.Cells(headerRow, ws.Columns.Count).End(xlToLeft).Column
    Dim endRow As Long
    endRow = QR_FindLastRow(ws, lastCol)
    If endRow < startRow Then
        Exit Sub
    End If

    ws.ResetAllPageBreaks
    ws.DisplayPageBreaks = True

    Dim breaks() As Long
    breaks = QR_GetPageBreakRows(ws)

    Dim r As Long
    Dim blockStart As Long
    Dim blockEnd As Long

    r = startRow
    Do While r <= endRow
        If QR_IsSubcategoryHeaderRow(ws, r, tickerCol) Then
            blockStart = r
            blockEnd = r
            Dim scan As Long
            For scan = r + 1 To endRow
                If QR_IsSubcategoryHeaderRow(ws, scan, tickerCol) Or QR_IsSectionHeaderRow(ws, scan, tickerCol) Then
                    Exit For
                End If
                blockEnd = scan
            Next scan

            Dim nextBreak As Long
            nextBreak = QR_GetNextBreakRow(breaks, blockStart, endRow + 1)
            If blockEnd >= nextBreak Then
                ws.HPageBreaks.Add Before:=ws.Rows(blockStart)
                ws.DisplayPageBreaks = True
                breaks = QR_GetPageBreakRows(ws)
            End If
        End If
        r = r + 1
    Loop
End Sub

Private Function QR_GetPageBreakRows(ByVal ws As Worksheet) As Long()
    Dim count As Long
    count = ws.HPageBreaks.Count
    Dim rows() As Long
    Dim i As Long
    If count = 0 Then
        ReDim rows(1 To 1)
        rows(1) = 0
        QR_GetPageBreakRows = rows
        Exit Function
    End If

    ReDim rows(1 To count)
    For i = 1 To count
        rows(i) = ws.HPageBreaks(i).Location.Row
    Next i
    QR_GetPageBreakRows = rows
End Function

Private Function QR_GetNextBreakRow(ByVal breaks As Variant, ByVal rowNum As Long, ByVal fallback As Long) As Long
    Dim i As Long
    Dim nextRow As Long
    nextRow = fallback
    For i = LBound(breaks) To UBound(breaks)
        If breaks(i) > rowNum And breaks(i) < nextRow Then
            nextRow = breaks(i)
        End If
    Next i
    QR_GetNextBreakRow = nextRow
End Function

Private Sub QR_AssignReturnValues(ByRef rowData As Variant, ByVal returnCols As Variant, ByVal values As Variant)
    Dim i As Long
    For i = LBound(returnCols) To UBound(returnCols)
        Dim colIndex As Long
        colIndex = CLng(returnCols(i))
        If colIndex > 0 Then
            If i <= UBound(values) Then
                rowData(colIndex) = values(i)
            End If
        End If
    Next i
End Sub

Private Function QR_GetSourceValue(ByVal sourceData As Variant, ByVal rowIndex As Long, ByVal colIndex As Long) As Variant
    If colIndex > 0 Then
        QR_GetSourceValue = sourceData(rowIndex, colIndex)
    Else
        QR_GetSourceValue = vbNullString
    End If
End Function

Private Function QR_CleanZeroValue(ByVal sourceKey As String, ByVal value As Variant) As Variant
    Dim normalized As String
    normalized = QR_Norm(sourceKey)

    If normalized = "marketvalue" Or normalized = "%oftotalassets" Then
        If IsNumeric(value) Then
            If CDbl(value) = 0 Then
                QR_CleanZeroValue = vbNullString
                Exit Function
            End If
        End If
    End If

    QR_CleanZeroValue = value
End Function

Private Function QR_BuildSortedPlanIndexes(ByVal sourceData As Variant, ByVal filterCol As Long, ByVal usePlanName As Boolean, ByVal planId As String, ByVal planName As String, ByVal orderCol As Long, ByVal broadCol As Long, ByVal assetClassCol As Long, ByVal categoryCol As Long, ByVal fundNameCol As Long) As Variant
    Dim temp() As Variant
    Dim count As Long
    Dim r As Long

    ReDim temp(1 To UBound(sourceData, 1), 1 To 2)
    count = 0

    For r = 1 To UBound(sourceData, 1)
        Dim matches As Boolean
        If filterCol > 0 Then
            If usePlanName Then
                matches = (StrComp(Trim$(CStr(sourceData(r, filterCol))), planName, vbTextCompare) = 0)
            Else
                matches = (StrComp(Trim$(CStr(sourceData(r, filterCol))), planId, vbTextCompare) = 0)
            End If
        Else
            matches = True
        End If

        If matches Then
            count = count + 1
            temp(count, 1) = r
            Dim broadLabel As String
            Dim categoryLabel As String
            Dim fundLabel As String
            Dim orderValue As Double

            broadLabel = ""
            categoryLabel = ""
            fundLabel = ""

            If broadCol > 0 Then
                broadLabel = Trim$(CStr(sourceData(r, broadCol)))
            End If
            If Len(broadLabel) = 0 And assetClassCol > 0 Then
                broadLabel = Trim$(CStr(sourceData(r, assetClassCol)))
            End If
            If categoryCol > 0 Then
                categoryLabel = Trim$(CStr(sourceData(r, categoryCol)))
            End If
            If fundNameCol > 0 Then
                fundLabel = Trim$(CStr(sourceData(r, fundNameCol)))
            End If

            If orderCol > 0 And IsNumeric(sourceData(r, orderCol)) Then
                orderValue = CDbl(sourceData(r, orderCol))
            Else
                orderValue = CDbl(count)
            End If

            temp(count, 2) = LCase$(broadLabel) & "|" & LCase$(categoryLabel) & "|" & Format$(orderValue, "000000.000") & "|" & LCase$(fundLabel)
        End If
    Next r

    If count = 0 Then
        Dim emptyResult(1 To 1) As Long
        emptyResult(1) = 0
        QR_BuildSortedPlanIndexes = emptyResult
        Exit Function
    End If

    Dim i As Long
    Dim j As Long
    For i = 1 To count - 1
        For j = i + 1 To count
            If CStr(temp(i, 2)) > CStr(temp(j, 2)) Then
                Dim tmpIdx As Variant
                Dim tmpOrder As Variant
                tmpIdx = temp(i, 1)
                tmpOrder = temp(i, 2)
                temp(i, 1) = temp(j, 1)
                temp(i, 2) = temp(j, 2)
                temp(j, 1) = tmpIdx
                temp(j, 2) = tmpOrder
            End If
        Next j
    Next i

    Dim output() As Long
    ReDim output(1 To count)
    For i = 1 To count
        output(i) = CLng(temp(i, 1))
    Next i

    QR_BuildSortedPlanIndexes = output
End Function

Private Function QR_BuildPlanIndexesInOrder(ByVal sourceData As Variant, ByVal filterCol As Long, ByVal usePlanName As Boolean, ByVal planId As String, ByVal planName As String) As Variant
    Dim temp() As Long
    Dim count As Long
    Dim r As Long

    ReDim temp(1 To UBound(sourceData, 1))
    count = 0

    For r = 1 To UBound(sourceData, 1)
        Dim matches As Boolean
        If filterCol > 0 Then
            If usePlanName Then
                matches = (StrComp(Trim$(CStr(sourceData(r, filterCol))), planName, vbTextCompare) = 0)
            Else
                matches = (StrComp(Trim$(CStr(sourceData(r, filterCol))), planId, vbTextCompare) = 0)
            End If
        Else
            matches = True
        End If

        If matches Then
            count = count + 1
            temp(count) = r
        End If
    Next r

    If count = 0 Then
        Dim emptyResult(1 To 1) As Long
        emptyResult(1) = 0
        QR_BuildPlanIndexesInOrder = emptyResult
        Exit Function
    End If

    Dim output() As Long
    ReDim output(1 To count)
    For r = 1 To count
        output(r) = temp(r)
    Next r

    QR_BuildPlanIndexesInOrder = output
End Function

Private Function QR_IsIncludedBroadCategory(ByVal broadLabel As String) As Boolean
    Select Case LCase$(Trim$(broadLabel))
        Case "allocation", "equity", "fixed income", "stable", "stable value", "money market", "money market-taxable", "cash", "cash equivalent", "cash equivalents"
            QR_IsIncludedBroadCategory = True
        Case Else
            QR_IsIncludedBroadCategory = False
    End Select
End Function

Private Function QR_NormalizeCategoryLabel(ByVal labelText As String) As String
    Dim cleaned As String
    cleaned = Replace$(labelText, Chr$(160), " ")
    cleaned = Trim$(cleaned)
    Do While InStr(cleaned, "  ") > 0
        cleaned = Replace$(cleaned, "  ", " ")
    Loop
    QR_NormalizeCategoryLabel = cleaned
End Function

Private Function QR_FindTargetColumn(ByVal targetHeaders As Variant, ByVal targetCols As Long, ByVal sourceKey As String, ByVal useReturnMetrics As Boolean) As Long
    Dim c As Long
    For c = 1 To targetCols
        Dim key As String
        key = QR_MapHeaderToSourceKey(CStr(targetHeaders(1, c)), useReturnMetrics)
        If QR_Norm(key) = QR_Norm(sourceKey) Then
            QR_FindTargetColumn = c
            Exit Function
        End If
    Next c
    QR_FindTargetColumn = 0
End Function

Private Sub QR_ClearRangeData(ByVal ws As Worksheet, ByVal startRow As Long, ByVal lastCol As Long)
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastRow >= startRow Then
        ws.Range(ws.Cells(startRow, 1), ws.Cells(lastRow, lastCol)).ClearContents
    End If
End Sub

Private Sub QR_ClearPeerBodyContents(ByVal ws As Worksheet)
    Dim startRow As Long
    startRow = 5
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    If lastRow < startRow Then
        Exit Sub
    End If
    ws.Range(ws.Cells(startRow, 1), ws.Cells(lastRow, 9)).ClearContents
End Sub

Private Sub QR_FormatOutputRange(ByVal ws As Worksheet, ByVal startRow As Long, ByVal rowCount As Long, ByVal targetCols As Long, ByVal targetHeaders As Variant, ByVal useReturnMetrics As Boolean)
    If rowCount <= 0 Then
        Exit Sub
    End If

    Dim endRow As Long
    endRow = startRow + rowCount - 1

    Dim tickerCol As Long
    tickerCol = QR_FindHeaderIndex(targetHeaders, "Ticker")

    Dim outputRange As Range
    Dim lastOutputCol As Long
    lastOutputCol = targetCols
    If LCase$(ws.Name) = LCase$(SH_PEER) And lastOutputCol > 9 Then
        lastOutputCol = 9
    End If
    endRow = QR_FindLastDataRow(ws, startRow, lastOutputCol, endRow)
    endRow = QR_RemoveDuplicateSubcategoryRows(ws, startRow, endRow, lastOutputCol, tickerCol)
    If LCase$(ws.Name) = LCase$(SH_PEER) Or LCase$(ws.Name) = LCase$(SH_PERF) Then
        endRow = QR_RemoveDuplicateBroadHeadersPeer(ws, startRow, endRow, lastOutputCol, tickerCol)
    End If
    Set outputRange = ws.Range(ws.Cells(startRow, 1), ws.Cells(endRow, lastOutputCol))
    QR_ResetOutputRegion outputRange
    outputRange.Font.Name = "Garamond"
    outputRange.Font.Size = 11

    Dim returnCols As Variant
    returnCols = QR_GetReturnColumns(targetHeaders, targetCols)
    Dim metricCols As Variant
    If LCase$(ws.Name) = LCase$(SH_PEER) Then
        metricCols = QR_GetPeerMetricColumns(targetHeaders, targetCols, tickerCol)
    End If
    Dim marketValueCol As Long
    marketValueCol = QR_FindTargetColumn(targetHeaders, targetCols, "MarketValue", useReturnMetrics)
    Dim peerTotalAssetsCol As Long
    If LCase$(ws.Name) = LCase$(SH_PEER) Then
        If marketValueCol > 0 Then
            peerTotalAssetsCol = marketValueCol
        Else
            peerTotalAssetsCol = 3
        End If
    End If

    Dim r As Long
    Dim fundIndex As Long
    fundIndex = 0
    Dim perfBandInitialized As Boolean
    Dim perfBandFlag As Long

    Dim formatRows As Long
    formatRows = endRow - startRow + 1

    For r = 0 To formatRows - 1
        Dim rowNum As Long
        rowNum = startRow + r

        Dim rowRange As Range
        Set rowRange = ws.Range(ws.Cells(rowNum, 1), ws.Cells(rowNum, lastOutputCol))

        rowRange.Font.Bold = False
        rowRange.Font.Italic = False
        rowRange.Interior.ColorIndex = xlNone

        Dim labelText As String
        labelText = Trim$(CStr(ws.Cells(rowNum, 1).Value))

        Dim hasOtherData As Boolean
        hasOtherData = QR_RowHasAnyData(ws, rowNum, 2, targetCols)

        Dim tickerValue As String
        If tickerCol > 0 Then
            tickerValue = Trim$(CStr(ws.Cells(rowNum, tickerCol).Value))
        Else
            tickerValue = ""
        End If

        If LCase$(ws.Name) = LCase$(SH_PEER) Then
            If Len(labelText) > 0 And Not hasOtherData Then
                If QR_IsIncludedBroadCategory(labelText) Then
                    fundIndex = 0
                    rowRange.Font.Bold = True
                ElseIf StrComp(labelText, "Average", vbTextCompare) <> 0 Then
                    rowRange.Font.Bold = True
                End If
            Else
                If StrComp(labelText, "Total Assets", vbTextCompare) = 0 Then
                    rowRange.Font.Bold = True
                    ws.Cells(rowNum, peerTotalAssetsCol).NumberFormat = "$#,##0"
                End If
                If Len(tickerValue) = 0 And Not IsEmpty(metricCols) Then
                    QR_ClearPeerMetricRow ws, rowNum, metricCols
                End If
            End If
        ElseIf Len(labelText) > 0 And Not hasOtherData Then
            If QR_IsIncludedBroadCategory(labelText) Then
                fundIndex = 0
                rowRange.Font.Bold = True
            Else
                fundIndex = 0
                rowRange.Font.Bold = True
            End If
        Else
            If StrComp(labelText, "Total Assets", vbTextCompare) = 0 Then
                rowRange.Font.Bold = True
                If marketValueCol > 0 Then
                    ws.Cells(rowNum, marketValueCol).NumberFormat = "$#,##0"
                End If
            End If

            If StrComp(labelText, "Average", vbTextCompare) = 0 Or (Len(tickerValue) = 0 And QR_RowHasReturnData(ws, rowNum, returnCols)) Then
                rowRange.Font.Italic = True
            End If
        End If
    Next r

    If LCase$(ws.Name) = LCase$(SH_PEER) Then
        QR_ApplySimpleZebra ws, startRow, endRow, lastOutputCol, True
        QR_EnsureAllocationRowFive ws, startRow, endRow, lastOutputCol
        QR_ApplyRow4Borders ws, lastOutputCol
    ElseIf LCase$(ws.Name) = LCase$(SH_PERF) Then
        QR_ApplySimpleZebra ws, startRow, endRow, lastOutputCol, False
        QR_EnsureAllocationRowFive ws, startRow, endRow, lastOutputCol
        QR_ApplyRow4Borders ws, lastOutputCol
        QR_AlignPerfStdDevColumn ws, lastOutputCol
    End If

    QR_ApplyNumericFormats ws, startRow, formatRows, targetCols, targetHeaders, useReturnMetrics
    If LCase$(ws.Name) = LCase$(SH_PEER) Then
        QR_EnforcePeerTotalAssetsFormat ws, startRow, formatRows, peerTotalAssetsCol
    End If
    If Not useReturnMetrics Then
        If LCase$(ws.Name) = LCase$(SH_PEER) Then
            QR_ApplyPeerDataFormats ws, startRow, formatRows, tickerCol, marketValueCol
        End If
        QR_ApplyRankConditionalFormatting ws, startRow, formatRows, targetCols, targetHeaders
        If LCase$(ws.Name) = LCase$(SH_PEER) Then
            QR_ApplyExpenseRatioConditionalFormatting ws, startRow, formatRows, targetCols, targetHeaders, tickerCol
        End If
    ElseIf LCase$(ws.Name) = LCase$(SH_PERF) Then
        QR_ApplyPerfDecimalFormats ws, startRow, formatRows, targetCols
        QR_ApplyPerfCategoryFit ws, startRow, formatRows
    End If

    If LCase$(ws.Name) = LCase$(SH_PEER) Then
        Dim peerEndRow As Long
        peerEndRow = QR_PeerEndRow(ws, endRow)
        QR_AlignPeerExpenseColumn ws, startRow, peerEndRow
        QR_ClearPeerOverflowFormatting ws, peerEndRow
        QR_CleanupPeerTail ws, peerEndRow
        endRow = peerEndRow
    ElseIf LCase$(ws.Name) = LCase$(SH_PERF) Then
        QR_CleanupPerfTail ws, endRow
    End If

    QR_ApplyOutputPageSetup ws, endRow, lastOutputCol
    QR_ResizeOutputTable ws, endRow, lastOutputCol
    If LCase$(ws.Name) = LCase$(SH_PEER) Then
        QR_RemoveConsecutiveSubcategoryHeadersPeer ws, startRow, endRow, lastOutputCol, tickerCol
    ElseIf LCase$(ws.Name) = LCase$(SH_PERF) Then
        QR_RemoveDoubleBlueBandsPerf ws, startRow, endRow
    End If

    QR_ApplyBroadHeaderBorders ws, startRow, endRow, lastOutputCol, tickerCol
    If LCase$(ws.Name) = LCase$(SH_PEER) Then
        QR_ForceRowAboveTotalAssetsWhite ws, startRow, endRow, lastOutputCol
    End If
End Sub

Private Sub QR_ApplyNumericFormats(ByVal ws As Worksheet, ByVal startRow As Long, ByVal rowCount As Long, ByVal targetCols As Long, ByVal targetHeaders As Variant, ByVal useReturnMetrics As Boolean)
    Dim endRow As Long
    endRow = startRow + rowCount - 1
    If useReturnMetrics Then
        Dim perfLastRow As Long
        perfLastRow = ws.Cells(ws.Rows.Count, 4).End(xlUp).Row
        If perfLastRow > endRow Then
            endRow = perfLastRow
        End If
    Else
        Dim peerLastRow As Long
        peerLastRow = ws.Cells(ws.Rows.Count, 5).End(xlUp).Row
        If peerLastRow > endRow Then
            endRow = peerLastRow
        End If
    End If

    Dim c As Long
    For c = 1 To targetCols
        Dim key As String
        key = QR_MapHeaderToSourceKey(CStr(targetHeaders(1, c)), useReturnMetrics)

        Select Case QR_Norm(key)
            Case "ticker"
                ws.Range(ws.Cells(startRow, c), ws.Cells(endRow, c)).HorizontalAlignment = xlCenter
            Case "marketvalue"
                ws.Range(ws.Cells(startRow, c), ws.Cells(endRow, c)).NumberFormat = "#,##0"
            Case "%oftotalassets"
                ws.Range(ws.Cells(startRow, c), ws.Cells(endRow, c)).NumberFormat = "0%"
            Case "rank_1yr", "rank_3yr", "rank_5yr", "rank_10yr"
                ws.Range(ws.Cells(startRow, c), ws.Cells(endRow, c)).NumberFormat = "0"
                ws.Range(ws.Cells(startRow, c), ws.Cells(endRow, c)).HorizontalAlignment = xlCenter
            Case "expenseratio"
                ws.Range(ws.Cells(startRow, c), ws.Cells(endRow, c)).NumberFormat = "0.00%"
            Case "return_1yr", "return_3yr", "return_5yr", "return_10yr", "indexreturn_1yr", "indexreturn_3yr", "indexreturn_5yr", "indexreturn_10yr", "categoryaverage_return_1yr", "categoryaverage_return_3yr", "categoryaverage_return_5yr", "categoryaverage_return_10yr"
                ws.Range(ws.Cells(startRow, c), ws.Cells(endRow, c)).NumberFormat = "0.00"
                ws.Range(ws.Cells(startRow, c), ws.Cells(endRow, c)).HorizontalAlignment = xlCenter
            Case "stddev_5yr"
                ws.Range(ws.Cells(startRow, c), ws.Cells(endRow, c)).NumberFormat = "0.00"
                ws.Range(ws.Cells(startRow, c), ws.Cells(endRow, c)).HorizontalAlignment = xlCenter
        End Select
    Next c
End Sub

Private Sub QR_EnforcePeerTotalAssetsFormat(ByVal ws As Worksheet, ByVal startRow As Long, ByVal rowCount As Long, ByVal valueCol As Long)
    If ws Is Nothing Then
        Exit Sub
    End If
    If valueCol <= 0 Then
        Exit Sub
    End If
    If rowCount <= 0 Then
        Exit Sub
    End If

    Dim endRow As Long
    endRow = startRow + rowCount - 1

    Dim r As Long
    For r = startRow To endRow
        If StrComp(Trim$(CStr(ws.Cells(r, 1).Value)), "Total Assets", vbTextCompare) = 0 Then
            With ws.Cells(r, valueCol)
                If IsNumeric(.Value) Then
                    .Value = WorksheetFunction.Round(.Value, 0)
                End If
                .NumberFormat = "$#,##0"
            End With
        End If
    Next r
End Sub

Private Sub QR_ApplyPeerDataFormats(ByVal ws As Worksheet, ByVal startRow As Long, ByVal rowCount As Long, ByVal tickerCol As Long, Optional ByVal marketValueCol As Long = 0)
    If rowCount <= 0 Then
        Exit Sub
    End If

    Dim formatSource As Range
    On Error Resume Next
    Set formatSource = ws.Range("E7:I7")
    On Error GoTo 0

    If formatSource Is Nothing Then
        Exit Sub
    End If

    Dim endRow As Long
    endRow = startRow + rowCount - 1
    Dim peerLastRow As Long
    peerLastRow = ws.Cells(ws.Rows.Count, 5).End(xlUp).Row
    If peerLastRow > endRow Then
        endRow = peerLastRow
    End If

    Dim r As Long
    For r = startRow To endRow
        Dim tickerValue As String
        tickerValue = vbNullString
        If tickerCol > 0 Then
            tickerValue = Trim$(CStr(ws.Cells(r, tickerCol).Value))
        End If

        If Len(tickerValue) > 0 Then
            formatSource.Copy
            ws.Range(ws.Cells(r, 5), ws.Cells(r, 9)).PasteSpecial xlPasteFormats
            Application.CutCopyMode = False
            If marketValueCol > 0 Then
                ws.Cells(r, marketValueCol).NumberFormat = "#,##0"
            End If
        End If

        Dim rowFill As Variant
        rowFill = ws.Cells(r, 1).Interior.Color

        Dim c As Long
        For c = 5 To 9
            If c >= 5 And c <= 8 Then
                GoTo ContinueFill
            End If
            If Len(Trim$(CStr(ws.Cells(r, c).Value))) = 0 Then
                ws.Cells(r, c).Interior.Color = rowFill
            End If
ContinueFill:
        Next c

        If Len(Trim$(CStr(ws.Cells(r, 2).Value))) = 0 And Len(tickerValue) > 0 Then
            With ws.Cells(r, 9)
                .Interior.ColorIndex = xlNone
                .NumberFormat = "General"
                .Font.ColorIndex = xlAutomatic
            End With
        End If
    Next r

    Application.CutCopyMode = False
End Sub

Private Sub QR_ResetOutputRegion(ByVal targetRange As Range)
    With targetRange
        .Borders.LineStyle = xlNone
        .Interior.ColorIndex = xlNone
        .Font.Bold = False
        .Font.Italic = False
        .Font.Underline = xlUnderlineStyleNone
        .Font.ColorIndex = xlAutomatic
        .FormatConditions.Delete
    End With
End Sub

Private Function QR_FindLastDataRow(ByVal ws As Worksheet, ByVal startRow As Long, ByVal lastCol As Long, ByVal fallbackRow As Long) As Long
    Dim c As Long
    Dim lastRow As Long
    lastRow = fallbackRow

    For c = 1 To lastCol
        Dim colLast As Long
        colLast = ws.Cells(ws.Rows.Count, c).End(xlUp).Row
        If colLast > lastRow Then
            lastRow = colLast
        End If
    Next c

    If lastRow < startRow Then
        lastRow = startRow
    End If

    QR_FindLastDataRow = lastRow
End Function

Private Sub QR_RemoveDoubleBlueBandsPeer(ByVal ws As Worksheet, ByVal startRow As Long, ByVal endRow As Long)
    QR_RemoveDoubleBlueBands ws, startRow, endRow
End Sub

Private Sub QR_RemoveDoubleBlueBandsPerf(ByVal ws As Worksheet, ByVal startRow As Long, ByVal endRow As Long)
    QR_RemoveDoubleBlueBands ws, startRow, endRow
End Sub

Private Sub QR_RemoveDoubleBlueBands(ByVal ws As Worksheet, ByVal startRow As Long, ByVal endRow As Long)
    Dim headerRow As Long
    headerRow = QR_FindHeaderRow(ws, Array("Ticker"))
    If headerRow = 0 Then
        Exit Sub
    End If

    Dim tickerCol As Long
    tickerCol = QR_FindHeaderIndex(ws.Range(ws.Cells(headerRow, 1), ws.Cells(headerRow, ws.Columns.Count).End(xlToLeft).Column).Value2, "Ticker")
    If tickerCol = 0 Then
        Exit Sub
    End If

    Dim lastCol As Long
    lastCol = ws.Cells(headerRow, ws.Columns.Count).End(xlToLeft).Column

    Dim r As Long
    For r = startRow To endRow - 1
        Dim rowRange As Range
        Dim nextRange As Range
        Set rowRange = ws.Range(ws.Cells(r, 1), ws.Cells(r, lastCol))
        Set nextRange = ws.Range(ws.Cells(r + 1, 1), ws.Cells(r + 1, lastCol))

        If QR_IsSubcategoryHeaderRow(ws, r, tickerCol) And QR_IsSubcategoryHeaderRow(ws, r + 1, tickerCol) Then
            nextRange.Interior.Pattern = xlNone
        End If

        If QR_RowIsBlueBand(rowRange) And QR_RowIsBlueBand(nextRange) Then
            nextRange.Interior.Pattern = xlNone
        End If
    Next r
End Sub

Private Function QR_RowIsBlueBand(ByVal rowRange As Range) As Boolean
    On Error Resume Next
    QR_RowIsBlueBand = (rowRange.Interior.Color = RGB(192, 230, 245))
    On Error GoTo 0
End Function

Private Function QR_IsSectionHeaderRow(ByVal ws As Worksheet, ByVal rowNum As Long, ByVal tickerCol As Long) As Boolean
    Dim tickerValue As String
    tickerValue = vbNullString
    If tickerCol > 0 Then
        tickerValue = Trim$(CStr(ws.Cells(rowNum, tickerCol).Value))
    End If

    If Len(tickerValue) > 0 Then
        QR_IsSectionHeaderRow = False
        Exit Function
    End If

    Dim labelText As String
    labelText = Trim$(CStr(ws.Cells(rowNum, 1).Value))
    If Len(labelText) = 0 Then
        QR_IsSectionHeaderRow = False
        Exit Function
    End If

    QR_IsSectionHeaderRow = QR_IsIncludedBroadCategory(labelText)
End Function

Private Function QR_IsSubcategoryHeaderRow(ByVal ws As Worksheet, ByVal rowNum As Long, ByVal tickerCol As Long) As Boolean
    Dim tickerValue As String
    tickerValue = vbNullString
    If tickerCol > 0 Then
        tickerValue = Trim$(CStr(ws.Cells(rowNum, tickerCol).Value))
    End If

    If Len(tickerValue) > 0 Then
        QR_IsSubcategoryHeaderRow = False
        Exit Function
    End If

    Dim labelText As String
    labelText = Trim$(CStr(ws.Cells(rowNum, 1).Value))
    If Len(labelText) = 0 Then
        QR_IsSubcategoryHeaderRow = False
        Exit Function
    End If

    If InStr(1, labelText, "Average", vbTextCompare) > 0 Then
        QR_IsSubcategoryHeaderRow = False
        Exit Function
    End If

    QR_IsSubcategoryHeaderRow = Not QR_IsIncludedBroadCategory(labelText)
End Function

Private Function QR_RemoveDuplicateSubcategoryRows(ByVal ws As Worksheet, ByVal startRow As Long, ByVal endRow As Long, ByVal lastCol As Long, ByVal tickerCol As Long) As Long
    Dim r As Long
    r = startRow
    Do While r < endRow
        If QR_IsSubcategoryHeaderRow(ws, r, tickerCol) And QR_IsSubcategoryHeaderRow(ws, r + 1, tickerCol) Then
            Dim labelA As String
            Dim labelB As String
            labelA = Trim$(CStr(ws.Cells(r, 1).Value))
            labelB = Trim$(CStr(ws.Cells(r + 1, 1).Value))
            If Len(labelB) = 0 Or StrComp(labelA, labelB, vbTextCompare) = 0 Then
                ws.Rows(r + 1).Delete
                endRow = endRow - 1
                GoTo ContinueLoop
            End If
        End If
        r = r + 1
ContinueLoop:
    Loop

    QR_RemoveDuplicateSubcategoryRows = endRow
End Function

Private Function QR_RemoveDuplicateBroadHeadersPeer(ByVal ws As Worksheet, ByVal startRow As Long, ByVal endRow As Long, ByVal lastCol As Long, ByVal tickerCol As Long) As Long
    Dim r As Long
    r = startRow
    Do While r < endRow
        If QR_IsBroadHeaderRow(ws, r, lastCol, tickerCol) Then
            If QR_IsBroadHeaderRow(ws, r + 1, lastCol, tickerCol) Then
                Dim labelText As String
                Dim nextLabel As String
                labelText = Trim$(CStr(ws.Cells(r, 1).Value))
                nextLabel = Trim$(CStr(ws.Cells(r + 1, 1).Value))
                If StrComp(labelText, nextLabel, vbTextCompare) = 0 Then
                    ws.Rows(r + 1).Delete
                    endRow = endRow - 1
                    GoTo ContinueLoop
                End If
            End If
        End If
        r = r + 1
ContinueLoop:
    Loop

    QR_RemoveDuplicateBroadHeadersPeer = endRow
End Function

Private Function QR_IsBroadHeaderRow(ByVal ws As Worksheet, ByVal rowNum As Long, ByVal lastCol As Long, ByVal tickerCol As Long) As Boolean
    Dim labelText As String
    labelText = Trim$(CStr(ws.Cells(rowNum, 1).Value))
    If Len(labelText) = 0 Then
        Exit Function
    End If
    If Not QR_IsIncludedBroadCategory(labelText) Then
        Exit Function
    End If
    If tickerCol > 0 Then
        If Len(Trim$(CStr(ws.Cells(rowNum, tickerCol).Value))) > 0 Then
            Exit Function
        End If
    End If
    If QR_RowHasAnyData(ws, rowNum, 2, lastCol) Then
        Exit Function
    End If
    QR_IsBroadHeaderRow = True
End Function

Private Sub QR_RemoveConsecutiveSubcategoryHeadersPeer(ByVal ws As Worksheet, ByVal startRow As Long, ByVal endRow As Long, ByVal lastCol As Long, ByVal tickerCol As Long)
    Dim r As Long
    For r = startRow To endRow - 1
        If QR_IsSubcategoryHeaderRow(ws, r, tickerCol) And QR_IsSubcategoryHeaderRow(ws, r + 1, tickerCol) Then
            With ws.Range(ws.Cells(r + 1, 1), ws.Cells(r + 1, lastCol)).Interior
                .Pattern = xlNone
                .ColorIndex = xlNone
            End With
        End If
    Next r
End Sub

Private Sub QR_ClearPeerOverflowFormatting(ByVal ws As Worksheet, ByVal endRow As Long)
    If endRow < 5 Then
        Exit Sub
    End If

    Dim startRow As Long
    startRow = endRow + 1
    Dim clearEnd As Long
    clearEnd = endRow + 100

    With ws.Range("E" & startRow & ":I" & clearEnd)
        .FormatConditions.Delete
        .Interior.Pattern = xlNone
        .Interior.ColorIndex = xlNone
    End With
End Sub

Private Function QR_PeerEndRow(ByVal ws As Worksheet, ByVal fallbackRow As Long) As Long
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    If lastRow < 5 Then
        QR_PeerEndRow = fallbackRow
        Exit Function
    End If

    Dim r As Long
    For r = 5 To lastRow
        If StrComp(Trim$(CStr(ws.Cells(r, 1).Value)), "Total Assets", vbTextCompare) = 0 Then
            QR_PeerEndRow = r
            Exit Function
        End If
    Next r

    If lastRow > 0 Then
        QR_PeerEndRow = lastRow
    Else
        QR_PeerEndRow = fallbackRow
    End If
End Function

Private Sub QR_CleanupPeerTail(ByVal ws As Worksheet, ByVal endRow As Long)
    If ws Is Nothing Then
        Exit Sub
    End If
    If endRow < 1 Then
        endRow = 1
    End If

    ws.Range("A" & (endRow + 1) & ":I" & ws.Rows.Count).Clear
    ws.Range("A" & (endRow + 1) & ":I" & ws.Rows.Count).ClearFormats
    ws.Range("J1:XFD" & ws.Rows.Count).Clear
    ws.Range("J1:XFD" & ws.Rows.Count).ClearFormats

    ws.Range("A" & (endRow + 1) & ":I" & (endRow + 200)).FormatConditions.Delete

    Dim lastUsedRow As Long
    lastUsedRow = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    If lastUsedRow > endRow + 5 Then
        MsgBox "Peer UsedRange still too large: " & lastUsedRow, vbExclamation
    End If
End Sub

Private Sub QR_ResizeOutputTable(ByVal ws As Worksheet, ByVal lastRow As Long, ByVal lastCol As Long)
    If ws.ListObjects.Count = 0 Then
        Exit Sub
    End If

    Dim lo As ListObject
    Set lo = ws.ListObjects(1)
    Dim headerRow As Long
    headerRow = lo.HeaderRowRange.Row
    lo.Resize ws.Range(ws.Cells(headerRow, 1), ws.Cells(lastRow, lastCol))
End Sub

Private Sub QR_ApplySampleFormatting(ByVal wsTarget As Worksheet, ByVal wsSample As Worksheet)
    Dim headerRow As Long
    headerRow = QR_FindHeaderRow(wsTarget, Array("Ticker"))
    If headerRow = 0 Then
        Exit Sub
    End If

    Dim sampleHeaderRow As Long
    sampleHeaderRow = QR_FindHeaderRow(wsSample, Array("Ticker"))
    If sampleHeaderRow = 0 Then
        Exit Sub
    End If

    Dim lastCol As Long
    lastCol = wsSample.Cells(sampleHeaderRow, wsSample.Columns.Count).End(xlToLeft).Column
    If LCase$(wsTarget.Name) = LCase$(SH_PERF) And lastCol > 8 Then
        lastCol = 8
    End If

    Dim c As Long
    For c = 1 To lastCol
        wsTarget.Columns(c).ColumnWidth = wsSample.Columns(c).ColumnWidth
    Next c

    Dim r As Long
    For r = 1 To headerRow + 2
        wsTarget.Rows(r).RowHeight = wsSample.Rows(r).RowHeight
    Next r

    With wsTarget.PageSetup
        .Orientation = wsSample.PageSetup.Orientation
        .Zoom = wsSample.PageSetup.Zoom
        .FitToPagesWide = wsSample.PageSetup.FitToPagesWide
        .FitToPagesTall = wsSample.PageSetup.FitToPagesTall
        .LeftMargin = wsSample.PageSetup.LeftMargin
        .RightMargin = wsSample.PageSetup.RightMargin
        .TopMargin = wsSample.PageSetup.TopMargin
        .BottomMargin = wsSample.PageSetup.BottomMargin
        .HeaderMargin = wsSample.PageSetup.HeaderMargin
        .FooterMargin = wsSample.PageSetup.FooterMargin
        .CenterHorizontally = wsSample.PageSetup.CenterHorizontally
        .CenterVertically = wsSample.PageSetup.CenterVertically
    End With
End Sub

Private Sub QR_EnsurePerfHeaderLayout(ByVal wsPerf As Worksheet)
    If wsPerf Is Nothing Then
        Exit Sub
    End If

    Dim lastCol As Long
    lastCol = wsPerf.Cells(3, wsPerf.Columns.Count).End(xlToLeft).Column
    If lastCol = 0 Then
        Exit Sub
    End If

    Dim row3Count As Long
    row3Count = WorksheetFunction.CountA(wsPerf.Range(wsPerf.Cells(3, 1), wsPerf.Cells(3, lastCol)))
    Dim row4Count As Long
    row4Count = WorksheetFunction.CountA(wsPerf.Range(wsPerf.Cells(4, 1), wsPerf.Cells(4, lastCol)))

    If row3Count = 0 And row4Count > 0 Then
        wsPerf.Range(wsPerf.Cells(4, 1), wsPerf.Cells(4, lastCol)).Cut Destination:=wsPerf.Cells(3, 1)
    End If

    With wsPerf.Range(wsPerf.Cells(4, 1), wsPerf.Cells(4, lastCol))
        .ClearContents
        .Interior.Pattern = xlNone
        .Borders(xlEdgeTop).LineStyle = xlContinuous
        .Borders(xlEdgeTop).Weight = xlMedium
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Weight = xlMedium
    End With

    wsPerf.PageSetup.PrintTitleRows = "$1:$4"
    Application.CutCopyMode = False

    Dim row5Count As Long
    Dim row6Count As Long
    row5Count = WorksheetFunction.CountA(wsPerf.Range(wsPerf.Cells(5, 1), wsPerf.Cells(5, lastCol)))
    row6Count = WorksheetFunction.CountA(wsPerf.Range(wsPerf.Cells(6, 1), wsPerf.Cells(6, lastCol)))
    If row5Count = 0 And row6Count > 0 Then
        wsPerf.Rows(5).Delete
    End If
End Sub

Private Function QR_GetPeerMetricColumns(ByVal targetHeaders As Variant, ByVal targetCols As Long, ByVal tickerCol As Long) As Variant
    Dim cols() As Long
    Dim count As Long
    count = 0

    If tickerCol <= 0 Then
        ReDim cols(1 To 1)
        cols(1) = 0
        QR_GetPeerMetricColumns = cols
        Exit Function
    End If

    Dim c As Long
    For c = 1 To targetCols
        Dim key As String
        key = QR_MapHeaderToSourceKey(CStr(targetHeaders(1, c)), False)
        Select Case QR_Norm(key)
            Case "rank_1yr", "rank_3yr", "rank_5yr", "rank_10yr", "expenseratio"
                count = count + 1
                ReDim Preserve cols(1 To count)
                cols(count) = c
        End Select
    Next c

    If count = 0 Then
        ReDim cols(1 To 1)
        cols(1) = 0
    End If

    QR_GetPeerMetricColumns = cols
End Function

Private Sub QR_ClearPeerMetricRow(ByVal ws As Worksheet, ByVal rowNum As Long, ByVal metricCols As Variant)
    Dim i As Long
    For i = LBound(metricCols) To UBound(metricCols)
        Dim colIndex As Long
        colIndex = CLng(metricCols(i))
        If colIndex > 0 Then
            With ws.Cells(rowNum, colIndex)
                .ClearContents
                .Interior.ColorIndex = xlNone
                .Borders.LineStyle = xlNone
                .FormatConditions.Delete
                .NumberFormat = "General"
                .Font.ColorIndex = xlAutomatic
            End With
        End If
    Next i
End Sub

Private Sub QR_ApplyExpenseRatioConditionalFormatting(ByVal ws As Worksheet, ByVal startRow As Long, ByVal rowCount As Long, ByVal targetCols As Long, ByVal targetHeaders As Variant, ByVal tickerCol As Long)
    If tickerCol = 0 Then
        Exit Sub
    End If

    Dim expenseCol As Long
    expenseCol = 0

    Dim c As Long
    For c = 1 To targetCols
        Dim key As String
        key = QR_MapHeaderToSourceKey(CStr(targetHeaders(1, c)), False)
        If QR_Norm(key) = "expenseratio" Then
            expenseCol = c
            Exit For
        End If
    Next c

    If expenseCol = 0 Then
        Exit Sub
    End If

    Dim endRow As Long
    endRow = startRow + rowCount - 1

    Const EXP_RATIO_LOW As Double = 0.005
    Const EXP_RATIO_HIGH As Double = 0.0075

    Dim r As Long
    Dim firstDataRow As Long
    firstDataRow = 0
    For r = startRow To endRow
        Dim firstTicker As String
        firstTicker = vbNullString
        If tickerCol > 0 Then
            firstTicker = Trim$(CStr(ws.Cells(r, tickerCol).Value))
        End If
        If Len(firstTicker) > 0 And IsNumeric(ws.Cells(r, expenseCol).Value) Then
            firstDataRow = r
            Exit For
        End If
    Next r

    If firstDataRow = 0 Then
        Exit Sub
    End If

    Dim expenseRange As Range
    Set expenseRange = ws.Range(ws.Cells(firstDataRow, expenseCol), ws.Cells(endRow, expenseCol))
    expenseRange.FormatConditions.Delete

    Dim firstCell As Range
    Set firstCell = ws.Cells(firstDataRow, expenseCol)

    Dim tickerCell As Range
    Set tickerCell = ws.Cells(firstDataRow, tickerCol)

    With expenseRange.FormatConditions.Add(Type:=xlExpression, Formula1:="=AND(" & tickerCell.Address(True, False) & "<>"""",ISNUMBER(" & firstCell.Address(False, False) & ")," & firstCell.Address(False, False) & "<=" & CStr(EXP_RATIO_LOW) & ")")
        .Interior.Color = RGB(0, 153, 0)
    End With
    With expenseRange.FormatConditions.Add(Type:=xlExpression, Formula1:="=AND(" & tickerCell.Address(True, False) & "<>"""",ISNUMBER(" & firstCell.Address(False, False) & ")," & firstCell.Address(False, False) & ">" & CStr(EXP_RATIO_LOW) & "," & firstCell.Address(False, False) & "<=" & CStr(EXP_RATIO_HIGH) & ")")
        .Interior.Color = RGB(255, 255, 0)
    End With
    With expenseRange.FormatConditions.Add(Type:=xlExpression, Formula1:="=AND(" & tickerCell.Address(True, False) & "<>"""",ISNUMBER(" & firstCell.Address(False, False) & ")," & firstCell.Address(False, False) & ">" & CStr(EXP_RATIO_HIGH) & ")")
        .Interior.Color = RGB(255, 0, 0)
    End With
End Sub

Private Sub QR_ApplyPeerHeaderFills(ByVal ws As Worksheet, ByVal lastOutputCol As Long)
    Dim row5 As Range
    Dim row6 As Range
    Set row5 = ws.Range(ws.Cells(5, 1), ws.Cells(5, lastOutputCol))
    Set row6 = ws.Range(ws.Cells(6, 1), ws.Cells(6, lastOutputCol))

    row5.Interior.Color = RGB(191, 191, 191)
    row6.Interior.Color = RGB(192, 230, 245)
End Sub

Private Sub QR_ApplySimpleZebra(ByVal ws As Worksheet, ByVal startRow As Long, ByVal endRow As Long, ByVal lastOutputCol As Long, ByVal startBlue As Boolean)
    Dim r As Long
    For r = startRow To endRow
        Dim rowRange As Range
        Set rowRange = ws.Range(ws.Cells(r, 1), ws.Cells(r, lastOutputCol))
        If (r - startRow) Mod 2 = 0 Then
            If startBlue Then
                rowRange.Interior.Color = RGB(192, 230, 245)
            Else
                rowRange.Interior.ColorIndex = xlNone
            End If
        Else
            If startBlue Then
                rowRange.Interior.ColorIndex = xlNone
            Else
                rowRange.Interior.Color = RGB(192, 230, 245)
            End If
        End If
    Next r
End Sub

Private Sub QR_ApplyRow4Borders(ByVal ws As Worksheet, ByVal lastOutputCol As Long)
    If ws Is Nothing Then
        Exit Sub
    End If
    If lastOutputCol <= 0 Then
        Exit Sub
    End If

    Dim rowRange As Range
    Set rowRange = ws.Range(ws.Cells(4, 1), ws.Cells(4, lastOutputCol))
    rowRange.Borders(xlEdgeTop).LineStyle = xlContinuous
    rowRange.Borders(xlEdgeTop).Weight = xlMedium
    If LCase$(ws.Name) = LCase$(SH_PEER) Then
        rowRange.Borders(xlEdgeBottom).LineStyle = xlNone
    Else
        rowRange.Borders(xlEdgeBottom).LineStyle = xlContinuous
        rowRange.Borders(xlEdgeBottom).Weight = xlMedium
    End If
End Sub

Private Sub QR_ApplyBroadHeaderBorders(ByVal ws As Worksheet, ByVal startRow As Long, ByVal endRow As Long, ByVal lastCol As Long, ByVal tickerCol As Long)
    If ws Is Nothing Then
        Exit Sub
    End If
    If endRow < startRow Then
        Exit Sub
    End If
    If lastCol <= 0 Then
        Exit Sub
    End If

    Dim r As Long
    For r = startRow To endRow
        If QR_IsBroadHeaderRow(ws, r, lastCol, tickerCol) Then
            Dim rowRange As Range
            Set rowRange = ws.Range(ws.Cells(r, 1), ws.Cells(r, lastCol))
            With rowRange.Borders(xlEdgeTop)
                .LineStyle = xlContinuous
                .Weight = xlMedium
            End With
            With rowRange.Borders(xlEdgeBottom)
                .LineStyle = xlContinuous
                .Weight = xlMedium
            End With
        End If
    Next r
End Sub

Private Sub QR_AlignPeerExpenseColumn(ByVal ws As Worksheet, ByVal startRow As Long, ByVal endRow As Long)
    If ws Is Nothing Then
        Exit Sub
    End If
    If endRow < startRow Then
        Exit Sub
    End If

    Dim colIndex As Long
    colIndex = 9
    With ws.Range(ws.Cells(startRow, colIndex), ws.Cells(endRow, colIndex))
        .VerticalAlignment = xlCenter
        .HorizontalAlignment = xlCenter
        .IndentLevel = 0
        .ShrinkToFit = False
        .WrapText = False
        .Borders.LineStyle = xlNone
    End With
End Sub

Private Sub QR_NormalizePeerColumnI(ByVal ws As Worksheet)
    If ws Is Nothing Then
        Exit Sub
    End If

    Dim headerRow As Long
    headerRow = 3
    Dim totalRow As Long
    totalRow = QR_PeerEndRow(ws, 5)
    If totalRow < 5 Then
        totalRow = 5
    End If

    With ws.Range("I" & headerRow & ":I" & headerRow)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = False
        .ShrinkToFit = True
    End With

    Dim baseHeight As Double
    baseHeight = ws.Rows(5).RowHeight
    Dim r As Long
    For r = 5 To totalRow
        ws.Rows(r).RowHeight = baseHeight
    Next r

    With ws.Range("I5:I" & totalRow)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .IndentLevel = 0
        .WrapText = False
        .ShrinkToFit = False
        .Borders.LineStyle = xlNone
    End With

    With ws.Range("I" & (totalRow + 1) & ":I" & (totalRow + 200))
        .Borders.LineStyle = xlNone
        .FormatConditions.Delete
        .Interior.Pattern = xlNone
    End With
End Sub

Private Sub QR_ForceRowAboveTotalAssetsWhite(ByVal ws As Worksheet, ByVal startRow As Long, ByVal endRow As Long, ByVal lastOutputCol As Long)
    Dim totalRow As Long
    totalRow = 0

    Dim r As Long
    For r = startRow To endRow
        If StrComp(Trim$(CStr(ws.Cells(r, 1).Value)), "Total Assets", vbTextCompare) = 0 Then
            totalRow = r
            Exit For
        End If
    Next r

    If totalRow > 6 Then
        With ws.Range(ws.Cells(totalRow - 1, 1), ws.Cells(totalRow - 1, lastOutputCol))
            .Interior.Pattern = xlNone
            .FormatConditions.Delete
        End With
    End If
End Sub

Private Sub QR_CleanupPerfTail(ByVal ws As Worksheet, ByVal endRow As Long)
    If ws Is Nothing Then
        Exit Sub
    End If
    If endRow < 1 Then
        endRow = 1
    End If

    ws.Range("I1:XFD" & endRow).Clear
    ws.Range("A" & (endRow + 1) & ":H1048576").Clear
    ws.Range("A" & (endRow + 1) & ":H1048576").ClearFormats

    If ws.ListObjects.Count > 0 Then
        Dim lo As ListObject
        Set lo = ws.ListObjects(1)
        lo.Resize ws.Range(ws.Cells(3, 1), ws.Cells(endRow, 8))
    End If
End Sub

Private Sub QR_AddSectionPageBreaks(ByVal ws As Worksheet, ByVal startRow As Long)
    If ws Is Nothing Then
        Exit Sub
    End If

    Dim lastCol As Long
    lastCol = ws.Cells(3, ws.Columns.Count).End(xlToLeft).Column
    If lastCol = 0 Then
        Exit Sub
    End If

    Dim endRow As Long
    endRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    If endRow < startRow Then
        Exit Sub
    End If

    Dim tickerCol As Long
    tickerCol = QR_FindTickerColumn(ws, lastCol)

    Dim r As Long
    For r = startRow To endRow
        Dim labelText As String
        labelText = Trim$(CStr(ws.Cells(r, 1).Value))
        If Len(labelText) = 0 Then
            GoTo NextRow
        End If

        Dim tickerText As String
        If tickerCol > 0 Then
            tickerText = Trim$(CStr(ws.Cells(r, tickerCol).Value))
        Else
            tickerText = ""
        End If

        If Len(tickerText) = 0 And Not QR_RowHasAnyData(ws, r, 2, lastCol) Then
            If StrComp(labelText, "Allocation", vbTextCompare) <> 0 And _
               (StrComp(labelText, "Equity", vbTextCompare) = 0 Or _
                StrComp(labelText, "Fixed Income", vbTextCompare) = 0 Or _
                StrComp(labelText, "Alternative Strategies", vbTextCompare) = 0 Or _
                StrComp(labelText, "Capital Preservation", vbTextCompare) = 0) Then
                ws.HPageBreaks.Add Before:=ws.Rows(r)
            End If
        End If
NextRow:
    Next r
End Sub

Private Sub QR_KeepBlocksTogether(ByVal ws As Worksheet, ByVal headerRow As Long, ByVal lastCol As Long, ByVal tickerCol As Long, ByVal isPerf As Boolean)
    If ws Is Nothing Then
        Exit Sub
    End If
    If lastCol <= 0 Then
        Exit Sub
    End If

    Dim endRow As Long
    endRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    If endRow < headerRow Then
        Exit Sub
    End If

    ws.ResetAllPageBreaks
    ws.DisplayPageBreaks = True

    Dim breaks() As Long
    breaks = QR_GetPageBreakRows(ws)

    Dim r As Long
    For r = headerRow + 2 To endRow
        If QR_IsSubcategoryBlockHeaderRow(ws, r, tickerCol, lastCol) Then
            Dim blockStart As Long
            Dim blockEnd As Long
            Dim lastFundRow As Long
            blockStart = r
            blockEnd = r
            lastFundRow = 0

            Dim scan As Long
            For scan = r + 1 To endRow
                If QR_IsSubcategoryBlockHeaderRow(ws, scan, tickerCol, lastCol) Or QR_IsSectionHeaderRow(ws, scan, tickerCol) Then
                    Exit For
                End If

                Dim scanLabel As String
                scanLabel = Trim$(CStr(ws.Cells(scan, 1).Value))
                If StrComp(scanLabel, "Total Assets", vbTextCompare) = 0 Then
                    Exit For
                End If

                If isPerf Then
                    blockEnd = scan
                    If InStr(1, scanLabel, "Average", vbTextCompare) > 0 Then
                        Exit For
                    End If
                Else
                    Dim tickerValue As String
                    tickerValue = vbNullString
                    If tickerCol > 0 Then
                        tickerValue = Trim$(CStr(ws.Cells(scan, tickerCol).Value))
                    End If
                    If Len(tickerValue) > 0 Then
                        lastFundRow = scan
                    End If
                End If
            Next scan

            If Not isPerf Then
                If lastFundRow > 0 Then
                    blockEnd = lastFundRow
                Else
                    blockEnd = blockStart
                End If
            End If

            Dim nextBreak As Long
            nextBreak = QR_GetNextBreakRow(breaks, blockStart, endRow + 1)
            If blockEnd >= nextBreak Then
                ws.HPageBreaks.Add Before:=ws.Rows(blockStart)
                ws.DisplayPageBreaks = False
                ws.DisplayPageBreaks = True
                breaks = QR_GetPageBreakRows(ws)
            End If
        End If
    Next r
End Sub

Private Function QR_IsSubcategoryBlockHeaderRow(ByVal ws As Worksheet, ByVal rowNum As Long, ByVal tickerCol As Long, ByVal lastCol As Long) As Boolean
    Dim labelText As String
    labelText = Trim$(CStr(ws.Cells(rowNum, 1).Value))
    If Len(labelText) = 0 Then
        Exit Function
    End If
    If InStr(1, labelText, "Average", vbTextCompare) > 0 Then
        Exit Function
    End If
    If QR_IsIncludedBroadCategory(labelText) Then
        Exit Function
    End If
    If tickerCol > 0 Then
        If Len(Trim$(CStr(ws.Cells(rowNum, tickerCol).Value))) > 0 Then
            Exit Function
        End If
    End If
    If Not ws.Cells(rowNum, 1).Font.Bold Then
        Exit Function
    End If
    If QR_RowHasAnyData(ws, rowNum, 2, lastCol) Then
        Exit Function
    End If

    QR_IsSubcategoryBlockHeaderRow = True
End Function

Private Function QR_FindTickerColumn(ByVal ws As Worksheet, ByVal lastCol As Long) As Long
    Dim r As Long
    Dim c As Long
    For r = 1 To 10
        For c = 1 To lastCol
            If StrComp(Trim$(CStr(ws.Cells(r, c).Value)), "Ticker", vbTextCompare) = 0 Then
                QR_FindTickerColumn = c
                Exit Function
            End If
        Next c
    Next r
    QR_FindTickerColumn = 0
End Function

Private Sub QR_EnsureAllocationRowFive(ByVal ws As Worksheet, ByVal startRow As Long, ByVal endRow As Long, ByVal lastOutputCol As Long)
    Dim allocRow As Long
    allocRow = 0

    Dim r As Long
    For r = startRow To endRow
        If StrComp(Trim$(CStr(ws.Cells(r, 1).Value)), "Allocation", vbTextCompare) = 0 Then
            allocRow = r
            Exit For
        End If
    Next r

    If allocRow = 0 Then
        Exit Sub
    End If

    If allocRow < 5 Then
        Debug.Print "Allocation header found above row 5 on " & ws.Name & ": " & allocRow
        Exit Sub
    End If

    Do While allocRow > 5
        If QR_RowHasAnyData(ws, allocRow - 1, 1, lastOutputCol) Then
            Exit Do
        End If
        ws.Rows(allocRow - 1).Delete
        allocRow = allocRow - 1
        endRow = endRow - 1
    Loop

    If allocRow = 5 Then
        Dim rowRange As Range
        Set rowRange = ws.Range(ws.Cells(5, 1), ws.Cells(5, lastOutputCol))
        rowRange.Font.Bold = True
        rowRange.Interior.Color = RGB(191, 191, 191)
        rowRange.Borders(xlEdgeTop).LineStyle = xlContinuous
        rowRange.Borders(xlEdgeTop).Weight = xlMedium
    End If
End Sub

Private Sub QR_AlignPerfStdDevColumn(ByVal ws As Worksheet, ByVal lastOutputCol As Long)
    If ws Is Nothing Then
        Exit Sub
    End If
    If lastOutputCol < 8 Then
        Exit Sub
    End If

    With ws.Range("D:H")
        .VerticalAlignment = xlCenter
    End With
    ws.Range("D3:H3").VerticalAlignment = xlCenter
    ws.Range("D4:H4").VerticalAlignment = xlCenter
End Sub

Private Sub QR_ApplyOutputPageSetup(ByVal ws As Worksheet, ByVal lastOutputRow As Long, ByVal lastOutputCol As Long)
    Dim lastColLetter As String
    lastColLetter = Split(ws.Cells(1, lastOutputCol).Address(True, False), "$")(0)

    With ws.PageSetup
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .CenterHorizontally = True
        .CenterVertically = False
        .LeftFooter = "Source: Ycharts"
        .CenterFooter = "&P of &N"
        .RightFooter = "Advisory Services offered through First Pacific Financial, Inc."
        .PrintArea = "$A$1:$" & lastColLetter & "$" & lastOutputRow
        If LCase$(ws.Name) = LCase$(SH_PEER) Or LCase$(ws.Name) = LCase$(SH_PERF) Then
            .PrintTitleRows = "$1:$4"
        End If
    End With
End Sub

Private Sub QR_ApplyPerfDecimalFormats(ByVal ws As Worksheet, ByVal startRow As Long, ByVal rowCount As Long, ByVal targetCols As Long)
    If rowCount <= 0 Then
        Exit Sub
    End If

    Dim endRow As Long
    endRow = startRow + rowCount - 1

    Dim c As Long
    For c = 4 To targetCols
        With ws.Range(ws.Cells(startRow, c), ws.Cells(endRow, c))
            .NumberFormat = "0.00"
            .HorizontalAlignment = xlCenter
        End With
    Next c
End Sub

Private Sub QR_ApplyPerfCategoryFit(ByVal ws As Worksheet, ByVal startRow As Long, ByVal rowCount As Long)
    If rowCount <= 0 Then
        Exit Sub
    End If

    Dim endRow As Long
    endRow = startRow + rowCount - 1

    With ws.Range(ws.Cells(startRow, 2), ws.Cells(endRow, 2))
        .ShrinkToFit = True
        .WrapText = False
    End With
End Sub

Private Function QR_RowHasAnyData(ByVal ws As Worksheet, ByVal rowNum As Long, ByVal startCol As Long, ByVal endCol As Long) As Boolean
    Dim c As Long
    For c = startCol To endCol
        If Len(Trim$(CStr(ws.Cells(rowNum, c).Value))) > 0 Then
            QR_RowHasAnyData = True
            Exit Function
        End If
    Next c
End Function

Private Function QR_RowHasReturnData(ByVal ws As Worksheet, ByVal rowNum As Long, ByVal returnCols As Variant) As Boolean
    Dim i As Long
    For i = LBound(returnCols) To UBound(returnCols)
        Dim colIndex As Long
        colIndex = CLng(returnCols(i))
        If colIndex > 0 Then
            If Len(Trim$(CStr(ws.Cells(rowNum, colIndex).Value))) > 0 Then
                QR_RowHasReturnData = True
                Exit Function
            End If
        End If
    Next i
End Function

Private Function QR_GetReturnColumns(ByVal targetHeaders As Variant, ByVal targetCols As Long) As Variant
    Dim cols() As Long
    Dim count As Long
    count = 0

    Dim c As Long
    For c = 1 To targetCols
        Dim headerName As String
        headerName = QR_Norm(targetHeaders(1, c))
        If InStr(headerName, "return") > 0 Or InStr(headerName, "yr") > 0 Or InStr(headerName, "std") > 0 Then
            count = count + 1
            ReDim Preserve cols(1 To count)
            cols(count) = c
        End If
    Next c

    If count = 0 Then
        ReDim cols(1 To 1)
        cols(1) = 0
    End If

    QR_GetReturnColumns = cols
End Function

Private Sub QR_ApplyRankConditionalFormatting(ByVal ws As Worksheet, ByVal startRow As Long, ByVal rowCount As Long, ByVal targetCols As Long, ByVal targetHeaders As Variant)
    If LCase$(ws.Name) = LCase$(SH_PEER) Then
        QR_ApplyPeerRankConditionalFormatting ws
        Exit Sub
    End If

    Dim headerRow As Long
    headerRow = QR_FindHeaderRow(ws, Array("Ticker"))
    If headerRow = 0 Then
        Exit Sub
    End If

    Dim tickerCol As Long
    tickerCol = QR_FindHeaderIndex(ws.Range(ws.Cells(headerRow, 1), ws.Cells(headerRow, targetCols)).Value2, "Ticker")
    If tickerCol = 0 Then
        Exit Sub
    End If

    Dim lastCol As Long
    lastCol = ws.Cells(headerRow, ws.Columns.Count).End(xlToLeft).Column

    Dim rankCols() As Long
    Dim rankCount As Long
    rankCount = 0

    Dim c As Long
    For c = 1 To lastCol
        Dim headerText As String
        headerText = Trim$(CStr(ws.Cells(headerRow, c).Value))
        Dim upperHeader As String
        upperHeader = vbNullString
        If headerRow > 1 Then
            upperHeader = Trim$(CStr(ws.Cells(headerRow - 1, c).Value))
        End If
        If (InStr(1, upperHeader, "Rank in Category", vbTextCompare) > 0) Or (InStr(1, headerText, "1 Yr", vbTextCompare) > 0 Or InStr(1, headerText, "3 Yrs", vbTextCompare) > 0 Or InStr(1, headerText, "5 Yrs", vbTextCompare) > 0 Or InStr(1, headerText, "10 Yrs", vbTextCompare) > 0) Then
            If InStr(1, headerText, "1 Yr", vbTextCompare) > 0 Or InStr(1, headerText, "3 Yrs", vbTextCompare) > 0 Or InStr(1, headerText, "5 Yrs", vbTextCompare) > 0 Or InStr(1, headerText, "10 Yrs", vbTextCompare) > 0 Then
                rankCount = rankCount + 1
                ReDim Preserve rankCols(1 To rankCount)
                rankCols(rankCount) = c
            End If
        End If
    Next c

    If rankCount = 0 Then
        For c = 1 To targetCols
            Dim key As String
            key = QR_MapHeaderToSourceKey(CStr(targetHeaders(1, c)), False)
            If QR_Norm(key) = "rank_1yr" Or QR_Norm(key) = "rank_3yr" Or QR_Norm(key) = "rank_5yr" Or QR_Norm(key) = "rank_10yr" Then
                rankCount = rankCount + 1
                ReDim Preserve rankCols(1 To rankCount)
                rankCols(rankCount) = c
            End If
        Next c
    End If

    If rankCount = 0 Then
        Exit Sub
    End If

    Dim endRow As Long
    endRow = startRow + rowCount - 1

    Dim fundRankRange As Range
    Dim r As Long
    For r = startRow To endRow
        Dim tickerValue As String
        tickerValue = Trim$(CStr(ws.Cells(r, tickerCol).Value))
        If Len(tickerValue) > 0 Then
            For c = 1 To rankCount
                If fundRankRange Is Nothing Then
                    Set fundRankRange = ws.Cells(r, rankCols(c))
                Else
                    Set fundRankRange = Union(fundRankRange, ws.Cells(r, rankCols(c)))
                End If
            Next c
        End If
    Next r

    If fundRankRange Is Nothing Then
        Exit Sub
    End If

    fundRankRange.FormatConditions.Delete

    Dim firstRankCell As Range
    Set firstRankCell = ws.Cells(startRow, rankCols(1))
    Dim tickerCell As Range
    Set tickerCell = ws.Cells(startRow, tickerCol)

    Dim rankCellAddr As String
    rankCellAddr = firstRankCell.Address(False, False)
    Dim tickerAddr As String
    tickerAddr = tickerCell.Address(True, False)

    With fundRankRange.FormatConditions.Add(Type:=xlExpression, Formula1:="=AND(" & tickerAddr & "<>"""",ISNUMBER(" & rankCellAddr & ")," & rankCellAddr & "<=25)")
        .Interior.Color = RGB(0, 153, 0)
        .StopIfTrue = True
    End With
    With fundRankRange.FormatConditions.Add(Type:=xlExpression, Formula1:="=AND(" & tickerAddr & "<>"""",ISNUMBER(" & rankCellAddr & ")," & rankCellAddr & ">25," & rankCellAddr & "<=50)")
        .Interior.Color = RGB(146, 208, 80)
        .StopIfTrue = True
    End With
    With fundRankRange.FormatConditions.Add(Type:=xlExpression, Formula1:="=AND(" & tickerAddr & "<>"""",ISNUMBER(" & rankCellAddr & ")," & rankCellAddr & ">50," & rankCellAddr & "<=75)")
        .Interior.Color = RGB(255, 255, 0)
        .StopIfTrue = True
    End With
    With fundRankRange.FormatConditions.Add(Type:=xlExpression, Formula1:="=AND(" & tickerAddr & "<>"""",ISNUMBER(" & rankCellAddr & ")," & rankCellAddr & ">75)")
        .Interior.Color = RGB(255, 0, 0)
        .StopIfTrue = True
    End With
End Sub

Private Sub QR_ApplyPeerRankConditionalFormatting(ByVal ws As Worksheet)
    Dim endRow As Long
    endRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    If endRow < 5 Then
        Exit Sub
    End If

    Dim rankRange As Range
    Set rankRange = ws.Range("E5:H" & endRow)
    rankRange.FormatConditions.Delete

    With rankRange.FormatConditions.Add(Type:=xlExpression, Formula1:="=AND($B5<>"""",ISNUMBER(E5),E5<=25)")
        .Interior.Color = RGB(0, 153, 0)
        .StopIfTrue = True
    End With
    With rankRange.FormatConditions.Add(Type:=xlExpression, Formula1:="=AND($B5<>"""",ISNUMBER(E5),E5>25,E5<=50)")
        .Interior.Color = RGB(146, 208, 80)
        .StopIfTrue = True
    End With
    With rankRange.FormatConditions.Add(Type:=xlExpression, Formula1:="=AND($B5<>"""",ISNUMBER(E5),E5>50,E5<=75)")
        .Interior.Color = RGB(255, 255, 0)
        .StopIfTrue = True
    End With
    With rankRange.FormatConditions.Add(Type:=xlExpression, Formula1:="=AND($B5<>"""",ISNUMBER(E5),E5>75)")
        .Interior.Color = RGB(255, 0, 0)
        .StopIfTrue = True
    End With
End Sub

Private Function QR_PickFolder(ByVal promptTitle As String) As String
    Dim fd As Object
    On Error Resume Next
    Set fd = Application.FileDialog(4)
    On Error GoTo 0

    If fd Is Nothing Then
        QR_PickFolder = InputBox("Paste full folder path:", promptTitle)
        Exit Function
    End If

    fd.Title = promptTitle

    If fd.Show = -1 Then
        QR_PickFolder = fd.SelectedItems(1)
        If Right$(QR_PickFolder, 1) = "\" Then
            QR_PickFolder = Left$(QR_PickFolder, Len(QR_PickFolder) - 1)
        End If
    Else
        QR_PickFolder = ""
    End If
End Function

Private Function QR_SafeFileName(ByVal s As String) As String
    Dim badChars As Variant
    badChars = Array("<", ">", ":", "\", "/", "|", "?", "*", Chr$(34))

    Dim i As Long
    For i = LBound(badChars) To UBound(badChars)
        s = Replace$(s, CStr(badChars(i)), "")
    Next i

    s = Trim$(s)

    QR_SafeFileName = s
End Function

Private Function QR_FormatAsOfDate(ByVal asOfValue As Variant) As String
    If IsDate(asOfValue) Then
        QR_FormatAsOfDate = Format$(CDate(asOfValue), "mm.dd.yyyy")
        Exit Function
    End If

    Dim textValue As String
    textValue = Trim$(CStr(asOfValue))
    If Len(textValue) = 0 Then
        QR_FormatAsOfDate = FILE_DATE_FALLBACK
        Exit Function
    End If

    QR_FormatAsOfDate = QR_SafeFileName(textValue)
End Function

Private Function QR_FormatAsOfDateDisplay(ByVal asOfValue As Variant) As String
    If IsDate(asOfValue) Then
        QR_FormatAsOfDateDisplay = Format$(CDate(asOfValue), "mm/dd/yyyy")
        Exit Function
    End If

    Dim textValue As String
    textValue = Trim$(CStr(asOfValue))
    If Len(textValue) = 0 Then
        QR_FormatAsOfDateDisplay = ""
        Exit Function
    End If

    QR_FormatAsOfDateDisplay = textValue
End Function

Private Function QR_AsOfText(ByVal asOfValue As Variant) As String
    Dim dt As Date
    If IsDate(asOfValue) Then
        dt = CDate(asOfValue)
        QR_AsOfText = Format$(dt, "mm.dd.yyyy")
        Exit Function
    End If

    If IsNumeric(asOfValue) Then
        If CDbl(asOfValue) > 20000 Then
            dt = DateSerial(1899, 12, 30) + CLng(asOfValue)
            QR_AsOfText = Format$(dt, "mm.dd.yyyy")
            Exit Function
        End If
    End If

    Dim textValue As String
    textValue = Trim$(CStr(asOfValue))
    If Len(textValue) = 0 Then
        QR_AsOfText = FILE_DATE_FALLBACK
        Exit Function
    End If

    QR_AsOfText = QR_SafeFileName(textValue)
End Function

Private Function QR_FormatAsOfDateShort(ByVal asOfValue As Variant) As String
    If IsDate(asOfValue) Then
        QR_FormatAsOfDateShort = Format$(CDate(asOfValue), "mm.dd.yyyy")
        Exit Function
    End If

    Dim textValue As String
    textValue = Trim$(CStr(asOfValue))
    If Len(textValue) = 0 Then
        QR_FormatAsOfDateShort = ""
        Exit Function
    End If

    QR_FormatAsOfDateShort = textValue
End Function

Private Sub QR_ApplyPageSetup(ByVal ws As Worksheet, ByVal setPrintTitles As Boolean)
    With ws.PageSetup
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .CenterHorizontally = True
        .CenterVertically = False
        .LeftFooter = "Source: Ycharts"
        .CenterFooter = "&P of &N"
        .RightFooter = "Advisory Services offered through First Pacific Financial, Inc."
        If setPrintTitles Then
            .PrintTitleRows = "$1:$4"
        Else
            .PrintTitleRows = vbNullString
        End If
    End With
End Sub
